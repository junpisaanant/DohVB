VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS169 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7380
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   15120
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6570
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10500
      TabIndex        =   8
      Top             =   6540
      Width           =   1215
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8220
      Top             =   6525
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1750
         Left            =   90
         TabIndex        =   1
         Top             =   150
         Width           =   11535
         Begin EMS.ComboSelect cboExp 
            Height          =   315
            Left            =   2520
            TabIndex        =   23
            Top             =   960
            Width           =   5800
            _ExtentX        =   10239
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtYearAccs169 
            Height          =   315
            Left            =   2520
            TabIndex        =   3
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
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
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   6060
            Picture         =   "frmACCS169.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   1320
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrgName1 
            Caption         =   "..."
            Height          =   315
            Left            =   3270
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   3690
            Picture         =   "frmACCS169.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   1320
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10020
            TabIndex        =   11
            Top             =   270
            Width           =   1215
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10020
            TabIndex        =   10
            Top             =   680
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtOrgAccs169 
            Height          =   315
            Left            =   3680
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   600
            Width           =   4605
            _ExtentX        =   8123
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
         Begin MSMask.MaskEdBox MskOrgAccs169 
            Height          =   315
            Left            =   2520
            TabIndex        =   16
            Top             =   600
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   0
            Left            =   2520
            TabIndex        =   17
            Top             =   1320
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   1
            Left            =   4890
            TabIndex        =   18
            Top             =   1320
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1560
            TabIndex        =   2
            Top             =   300
            Width           =   870
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4560
            TabIndex        =   22
            Top             =   1380
            Width           =   180
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2115
            TabIndex        =   21
            Top             =   1380
            Width           =   315
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1740
            TabIndex        =   20
            Top             =   660
            Width           =   690
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการค่าใช้จ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1245
            TabIndex        =   19
            Top             =   1020
            Width           =   1185
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   4545
         Left            =   90
         TabIndex        =   24
         Top             =   1920
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   8017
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS169.frx":0E00
         FormatStyle(2)  =   "frmACCS169.frx":0F5C
         FormatStyle(3)  =   "frmACCS169.frx":100C
         FormatStyle(4)  =   "frmACCS169.frx":10C0
         FormatStyle(5)  =   "frmACCS169.frx":1198
         FormatStyle(6)  =   "frmACCS169.frx":1250
         ImageCount      =   0
         PrinterProperties=   "frmACCS169.frx":1330
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   560
      Left            =   1470
      TabIndex        =   4
      Top             =   6480
      Width           =   6735
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6210
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   180
         Width           =   1005
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   7
         Top             =   150
         Width           =   5010
         _ExtentX        =   8837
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
   End
End
Attribute VB_Name = "frmACCS169"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS169"
Private Const SCREEN_ID = "ACCS169"
Private Const TITLE_NAME = "สืบค้นข้อมูลในการ์ดงบประมาณ"
Private mErrCode As Long

Private EXP As clsExpense

Private SCREEN_NO As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCondition As String
Dim blnEOF As Boolean

Dim tmSum As Double
Private iMode As Enum_ScrMode

Private Enum COL
   SEQ = 0
   TRANS_DATETIME
   TRANS_DESC
   BUDGET_AMT
   RESERVE_AMT
   DEBIT_AMT
   TOTAL_AMT
   ORDER_NO
   count
End Enum

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdEX.Enabled = False
         cmdPrint.Enabled = False
         chkToFile.value = UNCHECKED
         chkToFile.Enabled = False
         txtToFile.text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         
      Case Ready
         grdEX.Enabled = True
         cmdPrint.Enabled = True
         chkToFile.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearResult()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   SetLocalMode Initial
   
   mCondition = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

Private Sub Init_Grid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdEX, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบประมาณ", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผูกพัน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หักเงินฯ", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบประมาณคงเหลือ", 5, jgexAlignRight)
   
   m_TotalWidth = 33
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   txtYearAccs169.text = ""
   txtToFile.text = ""
   Mskdate(0).text = gConstMskDate
   Mskdate(1).text = gConstMskDate
   cboExp.listindex = -1
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs169.text = gConstOrgFormat
      MskOrgAccs169.tag = ""
      txtOrgAccs169.text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   iMode = Initial
   If grdEX.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(iMode)
   
   mCondition = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle

Validate = False

   If Trim$(txtYearAccs169.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYearAccs169.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_BudgetYear(txtYearAccs169.text, , True) Then
      mLock.UnlockUI
      If txtYearAccs169.Visible And txtYearAccs169.Enabled Then
         txtYearAccs169.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
     
'   If Len(Trim$(txtYearAccs169.text)) <> 0 Then
'      If Len(Trim$(txtYearAccs169.text)) <> 4 Then
'         Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ 4 หลัก ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         txtYearAccs169.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If

   If Not Global_Validate_OrgCode(MskOrgAccs169, txtOrgAccs169, "หน่วยงาน", True) Then
      mLock.UnlockUI
      MskOrgAccs169.SetFocus
      GoTo BEFORE_EXIT
   End If
            
   If Trim$(cboExp.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการค่าใช้จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboExp.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(Mskdate(0), Mskdate(1), " วันที่จาก ", " วันที่ถึง ", True) Then
      mLock.UnlockUI
      Mskdate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Mskdate(1).text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Mskdate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
 ' ให้ค้นหาแค่เฉพาะวันที่ ที่อยู่ใช่ช่วงปีงบประมาณ
 ' If GetBudgetYear(Mskdate(0).text) <> GetBudgetYear(Mskdate(1).text) Or GetBudgetYear(Mskdate(0).text) <> txtYearAccs169.text Or GetBudgetYear(Mskdate(1).text) <> txtYearAccs169.text Then
 '     Call GetResMsg(0, GetMsg(Invalid_Data, "ช่วงวันที่กันเงิน", "[ต้องอยู่ในปีงบประมาณเดียวกัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
 '     mLock.UnlockUI
 '     Mskdate(0).SetFocus
 '     GoTo BEFORE_EXIT
 '  End If


Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData(COL.count) As String
Dim i As Long
Dim cls As clsPipeData

Dim sBUDGET_YEAR As String
Dim sDATE_FROM As String
Dim sDATE_TO As String
Dim sOption As String

Dim sOrgFrom As String
Dim sOrgTo As String
Dim bFirstDetail As Boolean
Dim sOldType As String
Dim sStage As String
Dim tmpi As Integer

Dim transDesc As String
Dim budgetAmt As String
Dim reserveAmt As String
Dim debitAmt As String
Dim orderNo As String
   
Dim exAmt As Double

   LoadData = False

   mCArray.Clear
   
   Call SetPrintCondition
   
   sBUDGET_YEAR = Trim$(txtYearAccs169.text)
   sDATE_FROM = Trim$(Mskdate(0).text)
   sDATE_TO = Trim$(Mskdate(1).text)
   
   Dim sExpID As String
   
   tmpi = cboExp.value
   sExpID = EXP.EXP_ID(tmpi)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", MskOrgAccs169.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE_FR", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE_TO", DateDMY2YMD(sDATE_TO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXP_ID", sExpID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_SrhExpenseCard", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.TRANS_DATETIME, "TRANS_DATETIME")
   Call cls.SetValue(COL.TRANS_DESC, "TRANS_DESC")
   Call cls.SetValue(COL.BUDGET_AMT, "BUDGET_AMT")
   Call cls.SetValue(COL.RESERVE_AMT, "RESERVE_AMT ")
   Call cls.SetValue(COL.DEBIT_AMT, "DEBIT_AMT")
   Call cls.SetValue(COL.ORDER_NO, "ORDER_NO")

   For i = 0 To Rowcount - 1

      transDesc = cls.GetValue(COL.TRANS_DESC)
      budgetAmt = cls.GetValue(COL.BUDGET_AMT)
      reserveAmt = cls.GetValue(COL.RESERVE_AMT)
      debitAmt = cls.GetValue(COL.DEBIT_AMT)
      orderNo = cls.GetValue(COL.ORDER_NO)
      
      pData(COL.TRANS_DESC) = transDesc
      pData(COL.TRANS_DATETIME) = ThaiDate(cls.GetValue(COL.TRANS_DATETIME))
      pData(COL.BUDGET_AMT) = Format_Money(budgetAmt)
      pData(COL.RESERVE_AMT) = Format_Money(reserveAmt)
      
      If val(orderNo) = 1 Then
         
         pData(COL.SEQ) = ""
         pData(COL.DEBIT_AMT) = Format_Money(debitAmt)
         tmSum = val(budgetAmt)
         pData(COL.TOTAL_AMT) = ""
         
      End If
      
      If val(orderNo) = 2 Then
      
         pData(COL.SEQ) = i
         If InStr(1, transDesc, "เงินเบิกเกินส่งคืน") <> 0 Then
                pData(COL.DEBIT_AMT) = Format_Money(str(val(budgetAmt) * -1))
                exAmt = exAmt + val(budgetAmt)
         Else
                pData(COL.DEBIT_AMT) = Format_Money(debitAmt)
         End If
        
         tmSum = tmSum + val(budgetAmt)
         pData(COL.TOTAL_AMT) = Format_Money(str(tmSum))
         
      End If
      
      If val(orderNo) = 3 Then
          
          pData(COL.SEQ) = ""
          pData(COL.DEBIT_AMT) = Format_Money(val(debitAmt) - exAmt)
          pData(COL.TOTAL_AMT) = ""
          
      End If

      mCArray.Add pData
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

Private Sub cboExp_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   ClearResult
   
   Call setModePrint(Initial)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboExp_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = CHECKED Then
      cmdToFile.Enabled = True

      txtToFile.Locked = False
      txtToFile.text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(Mskdate.Item(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Mskdate.Item(Index).Enabled Then Mskdate.Item(Index).SetFocus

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   Call ClearGrid
'   txtYearAccs169.SetFocus
   If txtYearAccs169.Enabled = True Then txtYearAccs169.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

Private Sub cmdFindOrgName1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnCmdOrgClick(MskOrgAccs169, txtOrgAccs169)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrgName1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = mCondition
   cls.ColumnFormat = "2|3|8|5|5|5|5"
   cls.ColumnAdjust = "0|0|0.9|0|0|0|0"

   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hWnd, True)
  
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
   
   ClearResult
   grdEX.Enabled = False

   If Not Validate Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      iMode = Initial
      mLock.UnlockUI
      If MskOrgAccs169.Visible And MskOrgAccs169.Enabled Then MskOrgAccs169.SetFocus
   Else
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If
   
   tmSum = 0
   grdEX.Enabled = True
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   SCREEN_NO = "ACCM102"
   Me.tag = SCREEN_NO
   
   Call InitForm_Style(Me, True, True)
   Call Init_Grid
   Call SetTabIndex
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   
   iMode = Initial
   Call setModePrint(iMode)
   
   MskOrgAccs169.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrgAccs169.tag = gUser.ORG_ID
   txtOrgAccs169.text = gUser.Org_Name

   Set EXP = New clsExpense
   Call EXP.init("", gUser.Default_Budget_Year, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, ""))) '
   Call EXP.LoadData_CboExpenseName(cboExp, False)
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs169.Enabled = True
      cmdFindOrgName1.Enabled = True
   Else
      MskOrgAccs169.Enabled = False
      cmdFindOrgName1.Enabled = False
   End If
   
   
BEFORE_EXIT:
   If Not mLock.UnlockUI Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock.UnlockUI Then mLock.UnlockUI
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

Private Sub setModePrint(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case Initial
         cmdPrint.Visible = True
         cmdPrint.Enabled = False
         chkToFile.value = UNCHECKED
         chkToFile.Enabled = False
         txtToFile.text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         
      Case Ready
         cmdPrint.Visible = True
         cmdPrint.Enabled = True
         chkToFile.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   ClearResult
   
   Call setModePrint(Initial)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(Mskdate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs169_Change()

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgAccs169.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   ClearResult
   
   Call setModePrint(Initial)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs169_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs169_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgAccs169)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs169_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs169_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrgAccs169) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgAccs169.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs169_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs169_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      cboExp.Clear
   
   If Len(Trim(txtYearAccs169.text)) = 4 Then
      Call EXP.init("", txtYearAccs169.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
      If Not EXP.LoadData_CboExpenseName(cboExp, False) Then
      cboExp.Clear
      GoTo BEFORE_EXIT
      End If
   End If
   
   ClearResult
   
   Call setModePrint(Initial)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs169_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs169_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccs169)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs169_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs169_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not AccValidate_BudgetYear(txtYearAccs169.text, , True) Then
      mLock.UnlockUI
      If txtYearAccs169.Visible And txtYearAccs169.Enabled Then
         txtYearAccs169.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call EXP.init("", txtYearAccs169.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   If Not EXP.LoadData_CboExpenseName(cboExp, False) Then
   cboExp.Clear
   GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs169_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYearAccs169.TabIndex = Index
   Index = Index + 1
   MskOrgAccs169.TabIndex = Index
   Index = Index + 1
   txtOrgAccs169.TabIndex = Index
   Index = Index + 1
   cboExp.TabIndex = Index
   Index = Index + 1
   Mskdate(0).TabIndex = Index
   Index = Index + 1
   Mskdate(1).TabIndex = Index
   Index = Index + 1

   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdEX.TabIndex = Index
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
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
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

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim pCondition As String
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""
         
   If Not Trim$(txtYearAccs169.text) = "" Then
      mCondition = mCondition & separateChar & Label3.Caption & " : " & txtYearAccs169.text
      separateChar = ", "
   End If
   
   If Not MskOrgAccs169.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & Label1.Caption & " " & MskOrgAccs169.text & " : " & txtOrgAccs169.text
      separateChar = ", "
   End If
   
   If Not cboExp.text = "" Then
      mCondition = mCondition & separateChar & Label2.Caption & " : " & cboExp.text
      separateChar = ", "
   End If
   
   If Not Mskdate(0).text = gConstMskDate Then
      mCondition = mCondition & separateChar & Label7.Caption & " : " & Mskdate(0).text
      If Not Mskdate(1).text = "" Then
         separateChar = " "
         mCondition = mCondition & separateChar & Label4.Caption & " : " & Mskdate(1).text
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

