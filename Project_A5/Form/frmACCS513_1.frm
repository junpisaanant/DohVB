VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS513_1 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9480
   ClientLeft      =   -2085
   ClientTop       =   3255
   ClientWidth     =   11895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9480
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   1
      Top             =   6700
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame 
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         Height          =   5415
         Index           =   2
         Left            =   -180
         TabIndex        =   11
         Top             =   -390
         Width           =   11295
         Begin GridEX20.GridEX grdSummary 
            Height          =   4695
            Left            =   120
            TabIndex        =   12
            Top             =   150
            Width           =   11085
            _ExtentX        =   19553
            _ExtentY        =   8281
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
            FormatStyle(1)  =   "frmACCS513_1.frx":0000
            FormatStyle(2)  =   "frmACCS513_1.frx":015C
            FormatStyle(3)  =   "frmACCS513_1.frx":020C
            FormatStyle(4)  =   "frmACCS513_1.frx":02C0
            FormatStyle(5)  =   "frmACCS513_1.frx":0398
            FormatStyle(6)  =   "frmACCS513_1.frx":0450
            FormatStyle(7)  =   "frmACCS513_1.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS513_1.frx":0550
         End
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00E8EFE0&
         Height          =   5415
         Index           =   0
         Left            =   -4710
         TabIndex        =   2
         Top             =   360
         Width           =   11295
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดงบเปรียบเทียบยอดบัญชีเงินฝาก"
            Height          =   375
            Left            =   7695
            TabIndex        =   4
            Top             =   4800
            Width           =   3495
         End
         Begin VB.CommandButton cmdAmount 
            Caption         =   "บันทึกยอดคงเหลือของบัญชีเงินฝาก"
            Height          =   375
            Left            =   4900
            TabIndex        =   3
            Top             =   4800
            Width           =   2655
         End
         Begin EMS.SmartTextBox txtYearMonth 
            Height          =   315
            Left            =   1680
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   200
            Width           =   1700
            _ExtentX        =   2990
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
         Begin GridEX20.GridEX grdRemain 
            Height          =   4000
            Left            =   135
            TabIndex        =   6
            Top             =   640
            Width           =   11055
            _ExtentX        =   19500
            _ExtentY        =   7064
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
            FormatStyle(1)  =   "frmACCS513_1.frx":0728
            FormatStyle(2)  =   "frmACCS513_1.frx":0884
            FormatStyle(3)  =   "frmACCS513_1.frx":0934
            FormatStyle(4)  =   "frmACCS513_1.frx":09E8
            FormatStyle(5)  =   "frmACCS513_1.frx":0AC0
            FormatStyle(6)  =   "frmACCS513_1.frx":0B78
            FormatStyle(7)  =   "frmACCS513_1.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmACCS513_1.frx":0C78
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำเดือน / ปี"
            Height          =   195
            Left            =   480
            TabIndex        =   7
            Top             =   260
            Width           =   1095
         End
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         Height          =   5415
         Index           =   1
         Left            =   -4410
         TabIndex        =   13
         Top             =   330
         Width           =   11295
         Begin VB.CommandButton cmdAdjAccount 
            Caption         =   "ปรับปรุงบัญชี"
            Height          =   375
            Left            =   9510
            TabIndex        =   14
            Top             =   4920
            Width           =   1695
         End
         Begin GridEX20.GridEX grdDaily 
            Height          =   4695
            Left            =   120
            TabIndex        =   15
            Top             =   150
            Width           =   11085
            _ExtentX        =   19553
            _ExtentY        =   8281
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
            FormatStyle(1)  =   "frmACCS513_1.frx":0E50
            FormatStyle(2)  =   "frmACCS513_1.frx":0FAC
            FormatStyle(3)  =   "frmACCS513_1.frx":105C
            FormatStyle(4)  =   "frmACCS513_1.frx":1110
            FormatStyle(5)  =   "frmACCS513_1.frx":11E8
            FormatStyle(6)  =   "frmACCS513_1.frx":12A0
            FormatStyle(7)  =   "frmACCS513_1.frx":1380
            ImageCount      =   0
            PrinterProperties=   "frmACCS513_1.frx":13A0
         End
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   495
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   873
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
   End
   Begin VB.CommandButton cmdPrintEF20 
      Caption         =   "พิมพ์แบบ EF20"
      Height          =   375
      Left            =   8775
      TabIndex        =   9
      Top             =   6700
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrintEF18 
      Caption         =   "พิมพ์แบบ EF18"
      Height          =   375
      Left            =   8775
      TabIndex        =   8
      Top             =   6700
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS513_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS513_1"
Private Const SCREEN_ID = "ACCS513_1"
Private Const TITLE_NAME = "รายละเอียดการลงบัญชีประจำเดือน"

Private Const MENU_NAME_0 = "ข้อมูลงบเปรียบเทียบยอดบัญชีเงินฝาก"
Private Const MENU_NAME_1 = "ข้อมูลการลงบัญชีรายวัน"
Private Const MENU_NAME_2 = "ข้อมูลการลงบัญชีแบบสรุป"

Private mArrayRemain As CgrdArray, mArrayDaily As CgrdArray, mArraySummary As CgrdArray
Private mGridRemain As CGridEX, mGridDaily As CGridEX, mGridSummary As CGridEX

Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private bFrom510 As Boolean
Private Enum COL_SUMMARY
   acc_code
   acc_name
   DR_AMT
   CR_AMT
   CF_DR_AMT
   CF_CR_AMT
   count
End Enum

Private Enum COL_DAILY
   JOURNAL_DATE = 0
   JOURNAL_NO
   acc_name
   acc_code
   DR_AMT
   CR_AMT
   AMT_TYPE
   JOURNAL_DESCRIPTION
   TMP_JOURNAL_NO
   JOURNAL_ID
   count
End Enum

Private Enum col
   BB_REMAIN_ID
   BOOK_BANK_ID
   BOOK_BANK_TYPE
   BOOK_BANK_NO
   BOOK_BANK_NAME
   BB_REMAIN_DATE
   BB_REMAIN_AMT
   TOTAL_GFMIS
   count
End Enum

Private mBudgetYear As String
Private mTbMMMonth As String
Private mTbMMYear  As String
Private mAdjAccount As Boolean

Public Property Let BUDGET_YEAR(val As String)
   mBudgetYear = val
End Property

Public Property Let MM_MONTH(val As String)
   mTbMMMonth = val
End Property

Public Property Let MM_YEAR(val As String)
   mTbMMYear = val
End Property

Public Property Let pF510(val As Boolean)
   bFrom510 = val
End Property

Public Property Let pAdjAccount(val As Boolean)
   mAdjAccount = val
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
Dim BBRemain_ColCount As Long, Daily_ColCount As Long, Summary_ColCount As Long
Dim BBRemain_GXColumns() As GXColumn, Daily_GXColumns() As GXColumn, Summary_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mGridRemain = New CGridEX
Set mGridDaily = New CGridEX
Set mGridSummary = New CGridEX
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdRemain, False, True, True)
   Call Grid_Init_Default(grdDaily, False, True, True)
   Call Grid_Init_Default(grdSummary, False, True, True)

   Call AddGridColumn(BBRemain_GXColumns, BBRemain_ColCount, jgexText, jgexEditNone, "BB_REMAIN_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(BBRemain_GXColumns, BBRemain_ColCount, jgexText, jgexEditNone, "BOOK_BANK_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(BBRemain_GXColumns, BBRemain_ColCount, jgexText, jgexEditNone, "BOOK_BANK_TYPE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(BBRemain_GXColumns, BBRemain_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีธนาคาร/รหัสเงินฝากคลัง", 3, jgexAlignCenter)
   Call AddGridColumn(BBRemain_GXColumns, BBRemain_ColCount, jgexText, jgexEditNone, "ชื่อบัญชีธนาคาร", 5, jgexAlignLeft)
   Call AddGridColumn(BBRemain_GXColumns, BBRemain_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ ณ วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(BBRemain_GXColumns, BBRemain_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 2, jgexAlignRight)
   Call AddGridColumn(BBRemain_GXColumns, BBRemain_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือตามบัญชีแยกประเภท", 5, jgexAlignRight)
   
   Call AddGridColumn(Daily_GXColumns, Daily_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
   Call AddGridColumn(Daily_GXColumns, Daily_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงการลงบัญชี", 4, jgexAlignCenter)
   Call AddGridColumn(Daily_GXColumns, Daily_ColCount, jgexText, jgexEditNone, "รายการ", 6, jgexAlignLeft)
   Call AddGridColumn(Daily_GXColumns, Daily_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(Daily_GXColumns, Daily_ColCount, jgexText, jgexEditNone, "เดบิต", 2, jgexAlignRight)
   Call AddGridColumn(Daily_GXColumns, Daily_ColCount, jgexText, jgexEditNone, "เครดิต", 2, jgexAlignRight)
   
   Call AddGridColumn(Summary_GXColumns, Summary_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(Summary_GXColumns, Summary_ColCount, jgexText, jgexEditNone, "รายการบัญชี", 7, jgexAlignLeft)
   Call AddGridColumn(Summary_GXColumns, Summary_ColCount, jgexText, jgexEditNone, "เดบิต (งวดนี้)", 3, jgexAlignRight)
   Call AddGridColumn(Summary_GXColumns, Summary_ColCount, jgexText, jgexEditNone, "เครดิต (งวดนี้)", 3, jgexAlignRight)
   Call AddGridColumn(Summary_GXColumns, Summary_ColCount, jgexText, jgexEditNone, "เดบิต (ยอดสะสม)", 3, jgexAlignRight)
   Call AddGridColumn(Summary_GXColumns, Summary_ColCount, jgexText, jgexEditNone, "เครดิต (ยอดสะสม)", 3, jgexAlignRight)
   
   m_TotalWidth = 18
   Call CrateGrid(grdRemain, BBRemain_GXColumns, m_TotalWidth, 300)
   Call CrateGrid(grdDaily, Daily_GXColumns, m_TotalWidth, 300)
   Call CrateGrid(grdSummary, Summary_GXColumns, 21, 300)

   grdRemain.Columns(4).Width = 2580
   grdRemain.Columns(5).Width = 3840
   grdRemain.Columns(6).Width = 1755
   grdRemain.Columns(7).Width = 2430
   grdRemain.Columns(8).Width = 2670
   
   grdDaily.Columns(1).Width = 1125
   grdDaily.Columns(2).Width = 2205


   Call mArrayRemain.Init(col.count)
   Call mArrayDaily.Init(COL_DAILY.count)
   Call mArraySummary.Init(COL_SUMMARY.count)


   Call mGridRemain.InitObject(grdRemain, mArrayRemain, , False)
   Call mGridDaily.InitObject(grdDaily, mArrayDaily, , False)
   Call mGridSummary.InitObject(grdSummary, mArraySummary, , False)

   
'   grdDaily.Columns(COL_DAILY.acc_name + 1).WordWrap = True
'   grdDaily.Columns(COL_DAILY.acc_name + 1).AllowSizing = True
'   grdDaily.Columns(COL_DAILY.acc_name + 1).MinRowsInCardView = 1
'   grdDaily.Columns(COL_DAILY.acc_name + 1).MaxRowsInCardView = 3
'   grdDaily.PreviewColumn = COL_DAILY.acc_name + 1
   
   mGridRemain.AutoSortColumn = False
   mGridRemain.NotColumnResize = True
   
   mGridDaily.AutoSortColumn = False
   mGridDaily.NotColumnResize = True
   
   mGridSummary.AutoSortColumn = False
   mGridSummary.NotColumnResize = True
   
    
   Set fmtCon = grdSummary.FmtConditions.Add(COL_SUMMARY.acc_name + 1, jgexEqual, "รวม")
      
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub cmdAdjAccount_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS510
   Set frm = New frmACCS510

   frm.BB_MONTH = mTbMMMonth
   frm.BB_YEAR = mTbMMYear
   frm.budgetYear = mBudgetYear
   frm.JournalNO = mArrayDaily(grdDaily.row, COL_DAILY.TMP_JOURNAL_NO)
   frm.pFrom513 = True
   Load frm
   Call Openform_Child(frm)
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdjAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS513_2
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS513_2
   
   frm.BUDGET_YEAR = mBudgetYear
   frm.MM_MONTH = mTbMMMonth
   frm.MM_YEAR = mTbMMYear
   frm.BOOK_BANK_ID = mArrayRemain(grdRemain.row, col.BOOK_BANK_ID)
   frm.BOOK_BANK_TYPE = mArrayRemain(grdRemain.row, col.BOOK_BANK_TYPE)
   frm.BB_NAME = mArrayRemain(grdRemain.row, col.BOOK_BANK_NAME)
   Load frm
   Call Openform_Child(frm, frmMain.hwnd, True)
   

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

Private Sub cmdPrintEF18_Click()
On Error GoTo ErrHandle
   Dim clsRep As clsReport
   Dim mErrCode As Long
   Dim sFirstDate As String
   Dim sLastDate As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

   sFirstDate = "01/" & mTbMMMonth & "/" & mTbMMYear
   sLastDate = ThaiDate(GetLastDateOfMonth(mTbMMMonth, mTbMMYear))
   
   Load frmPreview
         
   Set clsRep = New clsRptACCR511
   Set clsRep.VSPrinter = frmPreview.mSVSP
   Call clsRep.AddParam("ACCR511", "SCREEN_ID")
   Call clsRep.AddParam(mBudgetYear, "BUDGET_YEAR")
   Call clsRep.AddParam(gUser.ORG_CODE, "ORG_CODE")
   Call clsRep.AddParam(gUser.ORG_ID, "ORG_ID")
   Call clsRep.AddParam(gUser.ORG_NAME, "ORG_NAME")
   Call clsRep.AddParam(sFirstDate, "JOURNAL_DATE_FR")
   Call clsRep.AddParam(sLastDate, "JOURNAL_DATE_TO")
   Call clsRep.AddParam("", "REF_DOC_TYPE")
   Call clsRep.AddParam(mTbMMMonth, "TB_MM_MONTH")
   
   If Not clsRep.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintEF18_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintEF20_Click()
On Error GoTo ErrHandle
   Dim clsRep As clsReport
   Dim mErrCode As Long
   Dim sSeqNO As String
   Dim sSeqName As String
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If val(mTbMMMonth) >= 10 Then
      sSeqNO = Format$(val(mTbMMMonth) - 9, "00")
   Else
      sSeqNO = Format$(val(mTbMMMonth) + 3, "00")
   End If
   
   sSeqName = sSeqNO & " - " & LongMonthTH(val(mTbMMMonth))
   Load frmPreview
         
   Set clsRep = New clsRptACCR513
   Set clsRep.VSPrinter = frmPreview.mSVSP
   Call clsRep.AddParam("ACCR513", "SCREEN_ID")
   Call clsRep.AddParam(mBudgetYear, "BUDGET_YEAR")
   Call clsRep.AddParam(sSeqNO, "SEQ_NO_FR")
   Call clsRep.AddParam(sSeqNO, "SEQ_NO_TO")
   Call clsRep.AddParam(sSeqName, "SEQ_NAME_FR")
   Call clsRep.AddParam(Format_Org(gUser.ORG_FULLCODE), "ORG_CODE")
   Call clsRep.AddParam(gUser.ORG_ID, "ORG_ID")
   Call clsRep.AddParam(gUser.ORG_NAME, "ORG_NAME")
   Call clsRep.AddParam("N", "CLOSE_BG_FLAG")
   
   If Not clsRep.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintEF20_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtYearMonth.Text = LongMonthTH(val(mTbMMMonth)) & " " & mTbMMYear
   
   Me.tag = SCREEN_ID
   cmdAmount.tag = "ADD"
   cmdAdjAccount.tag = "ADJUST"
   
   Set mGridRemain = New CGridEX
   Set mArrayRemain = New CgrdArray
   
   Set mGridDaily = New CGridEX
   Set mArrayDaily = New CgrdArray
   
   Set mGridSummary = New CGridEX
   Set mArraySummary = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call initGrid
   bFromLoad = True
   
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
'   cmdPrintEF5.Visible = True
   cmdPrintEF18.Visible = False
   cmdPrintEF20.Visible = False
   Call LoadDataRemain
   Call LoadDataDaily
   Call LoadDataSummary
   If bFrom510 Then
      Call stbMainMenu.Click_Tab(1)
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

   Call SetTab
   Call Refresh_Tab_Control(Me)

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call stbMainMenu.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmACCS513_1 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'==================== Tab Manu ====================

Private Sub Set_TabMenu()
On Error GoTo ErrHandle
   Dim iX As Long
   
   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)
   End With
   
   For iX = 0 To 2
      Frame(iX).Visible = False
      Frame(iX).Left = 240
      Frame(iX).Top = 655
      Frame(iX).Width = 11295
      Frame(iX).height = 5415
      Frame(iX).BackColor = COLOR_TAB_PANEL
      Frame(iX).BorderStyle = 1
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   
   stbMainMenu.Left = 240
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGridRemain()
On Error GoTo ErrHandle
   Dim row As Long
   
   row = grdRemain.row
   If row < 1 Then GoTo BEFORE_EXIT
   If mArrayRemain.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   If mArrayRemain(row, col.BB_REMAIN_AMT) <> "-" Then
      cmdAmount.Enabled = False
   Else
      cmdAmount.Enabled = cBoolTag(cmdAmount.tag)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGridRemain")
   Err.Raise gErrhandler.LastErrNo, "FocusGridRemain", gErrhandler.LastErrMsg
End Sub

Private Sub grdRemain_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   Call FocusGridRemain

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdRemain_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer
    
    If Not mLock.lockUI Then
        Exit Sub
    End If

   For iX = 0 To 2
      Frame(iX).Visible = CBool(iX = Index)
   Next
   
   If Index = 0 Then
      cmdPrintEF18.Visible = False
      cmdPrintEF20.Visible = False
   ElseIf Index = 1 Then
      cmdPrintEF20.Visible = False
      cmdPrintEF18.Visible = True
      cmdPrintEF18.Enabled = mArrayDaily.ItemCount > 0
   ElseIf Index = 2 Then
      cmdPrintEF20.Visible = True
      cmdPrintEF18.Visible = False
      cmdPrintEF20.Enabled = mArraySummary.ItemCount > 0
      
   End If
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================================
Private Sub cmdAmount_Click()
On Error GoTo ErrHandle
   
   Dim frm511 As frmACCS511
   Dim frm512 As frmACCS512
   Dim sBBType As String
   Dim sBookBankId As String
   Dim bComplete As Boolean
   Set frm511 = New frmACCS511
   Set frm512 = New frmACCS512
   
   sBBType = mArrayRemain(grdRemain.row, col.BOOK_BANK_TYPE)
   sBookBankId = mArrayRemain(grdRemain.row, col.BOOK_BANK_ID)
   
   If sBBType = "E" Or sBBType = "T" Then
      frm512.S513 = True
      frm512.BB_MONTH = mTbMMMonth
      frm512.BB_YEAR = mTbMMYear
      frm512.budgetYear = mBudgetYear
      frm512.BB_NAME = mArrayRemain(grdRemain.row, col.BOOK_BANK_NAME)
      
      frm512.BB_ID = mArrayRemain(grdRemain.row, col.BOOK_BANK_ID)
      Load frm512
      If Not frm512.LOAD_COMPLETE Then
         Unload frm512
         GoTo BEFORE_EXIT
      End If
      Call Openform_Child(frm512, frmMain.hwnd, True)
   Else
      frm511.S513 = True
      frm511.BB_MONTH = mTbMMMonth
      frm511.BB_YEAR = mTbMMYear
      frm511.budgetYear = mBudgetYear
      frm511.BB_ID = mArrayRemain(grdRemain.row, col.BOOK_BANK_ID)
      frm511.BB_NAME = mArrayRemain(grdRemain.row, col.BOOK_BANK_NAME)
      frm511.acc_code = mArrayRemain(grdRemain.row, col.BOOK_BANK_NO)
      Load frm511
      If Not frm511.LOAD_COMPLETE Then
         Unload frm511
         GoTo BEFORE_EXIT
      End If
      Call Openform_Child(frm511, frmMain.hwnd, True)
   End If
   
   Unload Me
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAmount_Click")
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

Private Function AddVar(pSASD As Long, Optional OPTION_TYPE As String = "") As Boolean
On Error GoTo ErrHandle
   AddVar = False
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_MONTH", mTbMMMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_YYYY", mTbMMYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", OPTION_TYPE) Then GoTo BEFORE_EXIT
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function LoadDataSummary() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim i As Long
Dim sSeqNO As String
Dim cls As clsPipeData

Dim totDrAmt As Double
Dim totCrAmt As Double
Dim totCfDrAmt As Double
Dim totCfCrAmt As Double
Dim DrMmAmt As String
Dim CrMmAmt As String
Dim CfDrAmt As String
Dim CfCrAmt As String

totDrAmt = 0
totCrAmt = 0
totCfDrAmt = 0
totCfCrAmt = 0

   If val(mTbMMMonth) >= 10 Then
      sSeqNO = Format$(val(mTbMMMonth) - 9, "00")
   Else
      sSeqNO = Format$(val(mTbMMMonth) + 3, "00")
   End If
   
   
   pSASD = gSaSc.SASDAlloc
   mArraySummary.Clear


   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_FR", sSeqNO) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_TO", sSeqNO) Then GoTo BEFORE_EXIT
    
   'If Not AddVar(pSASD, "S") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_RepACCR513", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_SUMMARY.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL_SUMMARY.acc_name, "ACC_NAME")
   Call cls.SetValue(COL_SUMMARY.acc_code, "ACC_CODE")
   Call cls.SetValue(COL_SUMMARY.DR_AMT, "DR_MM_AMT")
   Call cls.SetValue(COL_SUMMARY.CR_AMT, "CR_MM_AMT")
   Call cls.SetValue(COL_SUMMARY.CF_DR_AMT, "CF_DR_MM_AMT")
   Call cls.SetValue(COL_SUMMARY.CF_CR_AMT, "CF_CR_MM_AMT")

   For i = 0 To RowCount - 1
      ReDim pData(COL_SUMMARY.count) As String

         DrMmAmt = Format_Money(cls.GetValue(COL_SUMMARY.DR_AMT))
         CrMmAmt = Format_Money(cls.GetValue(COL_SUMMARY.CR_AMT))
         CfDrAmt = Format_Money(cls.GetValue(COL_SUMMARY.CF_DR_AMT))
         CfCrAmt = Format_Money(cls.GetValue(COL_SUMMARY.CF_CR_AMT))
         
         totDrAmt = CDbl(Unformat_Money(DrMmAmt)) + totDrAmt
         totCrAmt = CDbl(Unformat_Money(CrMmAmt)) + totCrAmt
         totCfDrAmt = CDbl(Unformat_Money(CfDrAmt)) + totCfDrAmt
         totCfCrAmt = CDbl(Unformat_Money(CfCrAmt)) + totCfCrAmt
         
         pData(COL_SUMMARY.acc_name) = cls.GetValue(COL_SUMMARY.acc_name)
         pData(COL_SUMMARY.acc_code) = cls.GetValue(COL_SUMMARY.acc_code)
         pData(COL_SUMMARY.DR_AMT) = DrMmAmt
         pData(COL_SUMMARY.CR_AMT) = CrMmAmt
         pData(COL_SUMMARY.CF_DR_AMT) = CfDrAmt
         pData(COL_SUMMARY.CF_CR_AMT) = CfCrAmt
            
      mArraySummary.Add pData
      
      If i = RowCount - 1 Then
            pData(COL_SUMMARY.acc_name) = "รวม"
            pData(COL_SUMMARY.acc_code) = ""
            pData(COL_SUMMARY.DR_AMT) = Format_Money(str(totDrAmt))
            pData(COL_SUMMARY.CR_AMT) = Format_Money(str(totCrAmt))
            pData(COL_SUMMARY.CF_DR_AMT) = Format_Money(str(totCfDrAmt))
            pData(COL_SUMMARY.CF_CR_AMT) = Format_Money(str(totCfDrAmt))
            mArraySummary.Add pData
      End If
   Next i
   
   

BEFORE_EXIT:
   mGridSummary.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSummary")
   Err.Raise gErrhandler.LastErrNo, "LoadDataSummary", gErrhandler.LastErrMsg
End Function

Private Function LoadDataDaily() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim i As Long
Dim sOldJournalNo As String
Dim sOldAmtType As String
Dim bFirstDetail As Boolean
Dim pData() As String
Dim pData2() As String
Dim cls As clsPipeData
Dim sTmpJrDesc As String
Dim sTmpJournalNo As String

Dim newJrId As String
Dim oldJrId As String


   cmdAdjAccount.Enabled = False
   pSASD = gSaSc.SASDAlloc
   mArrayDaily.Clear
   If Not AddVar(pSASD, "D") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstTrialBalanceMMApprove", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_DAILY.count, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(COL_DAILY.JOURNAL_DATE, "JOURNAL_DATE")
   Call cls.SetValue(COL_DAILY.JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(COL_DAILY.acc_name, "ACC_NAME")
   Call cls.SetValue(COL_DAILY.acc_code, "ACC_CODE")
   Call cls.SetValue(COL_DAILY.DR_AMT, "DR_AMT")
   Call cls.SetValue(COL_DAILY.CR_AMT, "CR_AMT")
   Call cls.SetValue(COL_DAILY.AMT_TYPE, "AMT_TYPE")
   Call cls.SetValue(COL_DAILY.JOURNAL_DESCRIPTION, "JOURNAL_DESCRIPTION")
   Call cls.SetValue(COL_DAILY.JOURNAL_ID, "JOURNAL_ID")
   
   bFirstDetail = True
   sOldAmtType = ""
   oldJrId = ""
   
   For i = 0 To RowCount - 1
      ReDim pData(COL_DAILY.count) As String
      
      If i = 0 Then sTmpJournalNo = cls.GetValue(COL_DAILY.JOURNAL_NO)
      
      newJrId = cls.GetValue(COL_DAILY.JOURNAL_ID)
      pData(COL_DAILY.JOURNAL_DATE) = ThaiDate(cls.GetValue(COL_DAILY.JOURNAL_DATE))
      pData(COL_DAILY.JOURNAL_NO) = cls.GetValue(COL_DAILY.JOURNAL_NO)
      pData(COL_DAILY.acc_code) = cls.GetValue(COL_DAILY.acc_code)
      pData(COL_DAILY.acc_name) = cls.GetValue(COL_DAILY.acc_name)
      pData(COL_DAILY.DR_AMT) = Format_Money(cls.GetValue(COL_DAILY.DR_AMT))
      pData(COL_DAILY.CR_AMT) = Format_Money(cls.GetValue(COL_DAILY.CR_AMT))
      pData(COL_DAILY.AMT_TYPE) = cls.GetValue(COL_DAILY.AMT_TYPE)
      pData(COL_DAILY.JOURNAL_DESCRIPTION) = cls.GetValue(COL_DAILY.JOURNAL_DESCRIPTION)
      pData(COL_DAILY.JOURNAL_ID) = newJrId
      
      If i = 0 Then
          pData(COL_DAILY.TMP_JOURNAL_NO) = pData(COL_DAILY.JOURNAL_NO)
      Else
            If oldJrId = newJrId Then
                  pData(COL_DAILY.TMP_JOURNAL_NO) = pData(COL_DAILY.JOURNAL_NO)
                  pData(COL_DAILY.JOURNAL_DATE) = ""
                  pData(COL_DAILY.JOURNAL_NO) = ""
            End If
      End If
      
      
'      If sOldJournalNo = pData(COL_DAILY.JOURNAL_NO) Then
'         pData(COL_DAILY.JOURNAL_DATE) = ""
'         pData(COL_DAILY.JOURNAL_NO) = ""
'      ElseIf i > 0 Then
'         ReDim pData2(COL_DAILY.count) As String
'         pData2(COL_DAILY.acc_name) = "(" & sTmpJrDesc & ")"
'         pData2(COL_DAILY.TMP_JOURNAL_NO) = sTmpJournalNo
'         mArrayDaily.Add pData2
'      End If
      
'      sTmpJrDesc = pData(COL_DAILY.JOURNAL_DESCRIPTION)
'      sTmpJournalNo = pData(COL_DAILY.TMP_JOURNAL_NO)
'
'      If oldJrId <> newJrId Or oldJrId = "" Then
      If pData(COL_DAILY.AMT_TYPE) <> sOldAmtType And pData(COL_DAILY.AMT_TYPE) <> "" Then
         bFirstDetail = True
      Else
         bFirstDetail = False
      End If
'
      If pData(COL_DAILY.AMT_TYPE) <> "" Then
         pData(COL_DAILY.acc_name) = Format_Cr_Dr(pData(COL_DAILY.acc_name), pData(COL_DAILY.AMT_TYPE), bFirstDetail)
      End If
      
      If pData(COL_DAILY.JOURNAL_NO) <> "" Then sOldJournalNo = pData(COL_DAILY.JOURNAL_NO)
      
      sOldAmtType = pData(COL_DAILY.AMT_TYPE)
      mArrayDaily.Add pData
      oldJrId = newJrId


'      If i = RowCount - 1 Then
'         ReDim pData2(COL_DAILY.count) As String
'         pData2(COL_DAILY.acc_name) = "(" & pData(COL_DAILY.JOURNAL_DESCRIPTION) & ")"
'         pData2(COL_DAILY.TMP_JOURNAL_NO) = pData(COL_DAILY.TMP_JOURNAL_NO)
'         mArrayDaily.Add pData2
'      End If
   Next i
   
   If mArrayDaily.ColumnCount > 0 Then
      cmdAdjAccount.Enabled = cBoolTag(cmdAdjAccount.tag)
   Else
      cmdAdjAccount.Enabled = False
   End If
   
BEFORE_EXIT:
   mGridDaily.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataDaily")
   Err.Raise gErrhandler.LastErrNo, "LoadDataDaily", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRemain(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Long
Dim pData() As String
LoadDataRemain = False
   
   pSASD = gSaSc.SASDAlloc
   mArrayRemain.Clear
   cmdDetail.Enabled = False
   cmdAmount.Enabled = False
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstCompareBBRemian", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, col.count, rcode) Then GoTo BEFORE_EXIT

   
   For i = 0 To RowCount - 1
      ReDim pData(col.count) As String
      Call cls.SetValue(i, "RECORD")
      pData(col.BB_REMAIN_ID) = cls.GetValue(i)
      pData(col.BOOK_BANK_ID) = cls.GetValue(i)
      pData(col.BOOK_BANK_TYPE) = cls.GetValue(i)
      pData(col.BOOK_BANK_NO) = Format_BookBankNo(cls.GetValue(i))
      pData(col.BOOK_BANK_NAME) = cls.GetValue(i)
      pData(col.BB_REMAIN_DATE) = ThaiDate(cls.GetValue(i))
      pData(col.BB_REMAIN_AMT) = cls.GetValue(i)
      pData(col.BB_REMAIN_AMT) = Format_Number(IIf(pData(col.BB_REMAIN_AMT) = "", "-", pData(col.BB_REMAIN_AMT)))
      mArrayRemain.Add pData
   Next i
   
   cmdDetail.Enabled = True
   cmdAmount.Enabled = cBoolTag(cmdAmount.tag)
   
  LoadDataRemain = True
BEFORE_EXIT:
   mGridRemain.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRemain")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRemain", gErrhandler.LastErrMsg
End Function


