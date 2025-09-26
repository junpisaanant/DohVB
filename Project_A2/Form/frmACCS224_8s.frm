VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS224_8s 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "้ข้อมูลสัญญาเงินยืมทดรองจ่าย"
   ClientHeight    =   6705
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   8835
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6705
   ScaleWidth      =   8835
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1875
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   8715
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3090
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5595
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   7260
         TabIndex        =   4
         Top             =   720
         Width           =   1305
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   4440
         TabIndex        =   6
         Top             =   690
         Width           =   2475
         _ExtentX        =   4366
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2730
         TabIndex        =   8
         Top             =   330
         Width           =   4185
         _ExtentX        =   7382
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
         Left            =   1950
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   330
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
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   7260
         TabIndex        =   5
         Top             =   270
         Width           =   1305
      End
      Begin EMS.SmartTextBox txtBorrowName 
         Height          =   315
         Left            =   1950
         TabIndex        =   10
         Top             =   1050
         Width           =   4965
         _ExtentX        =   8758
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
         Left            =   1950
         TabIndex        =   13
         Top             =   1410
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
         Left            =   4455
         TabIndex        =   14
         Top             =   1410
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1950
         TabIndex        =   19
         Top             =   690
         Width           =   735
         _ExtentX        =   1296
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณที่จ่ายเงินยืม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   165
         TabIndex        =   20
         Top             =   750
         Width           =   1725
      End
      Begin VB.Label lblUser 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้ยืม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1380
         TabIndex        =   18
         Top             =   1110
         Width           =   510
      End
      Begin VB.Label lblInvoice_NO 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่สัญญาเงินยืม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3060
         TabIndex        =   17
         Top             =   750
         Width           =   1275
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงวันที่"
         Height          =   195
         Left            =   3840
         TabIndex        =   16
         Top             =   1463
         Width           =   495
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ยืม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1365
         TabIndex        =   15
         Top             =   1463
         Width           =   525
      End
      Begin VB.Label lblLocation 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลูกหนี้ของหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   525
         TabIndex        =   7
         Top             =   390
         Width           =   1365
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   6300
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7440
      TabIndex        =   0
      Top             =   6300
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4245
      Left            =   60
      TabIndex        =   2
      Top             =   1950
      Width           =   8715
      _ExtentX        =   15372
      _ExtentY        =   7488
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
      FormatStyle(1)  =   "frmACCS224_8s.frx":0000
      FormatStyle(2)  =   "frmACCS224_8s.frx":00E0
      FormatStyle(3)  =   "frmACCS224_8s.frx":023C
      FormatStyle(4)  =   "frmACCS224_8s.frx":02EC
      FormatStyle(5)  =   "frmACCS224_8s.frx":03A0
      FormatStyle(6)  =   "frmACCS224_8s.frx":0478
      FormatStyle(7)  =   "frmACCS224_8s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS224_8s.frx":0550
   End
End
Attribute VB_Name = "frmACCS224_8s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS224_8s"
Private Const SCREEN_ID = "ACCS224_8s"
Private Const TITLE_NAME = "ข้อมูลสัญญาเงินยืมทดรองจ่าย"


Private Enum col
   doc_no
   doc_date
   BORROW_NAME
   BORROW_POS
   BORROW_BG_YEAR
   DUE_DATE
   APPROVE_AMT
   REMAIN_AMT
   BORROW_DESC
   BORROW_ID
   count
End Enum

Private mcGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private bFromLoad As Boolean
Private mDocNo As String
Private mBorrowId As String
Private mCancel As Boolean
Private mDocDate As String
Private mBorrowName As String
Private mBorrowPos As String
Private mDueDate As String
Private mApprAmt As String
Private mRemainAmt As String
Private mBorrowDesc As String
Private mBorrowBgYear As String
Private mRevenueTypeId As String
Private mBudgetYear As String
Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property
Public Property Get pBorrowName() As String
   pBorrowName = mBorrowName
End Property
Public Property Get pBorrowPos() As String
   pBorrowPos = mBorrowPos
End Property
Public Property Get pDuaDate() As String
   pDuaDate = mDueDate
End Property
Public Property Get pApprAmt() As String
   pApprAmt = mApprAmt
End Property
Public Property Get pRemainAmt() As String
   pRemainAmt = mRemainAmt
End Property
Public Property Get pBorrowDesc() As String
   pBorrowDesc = mBorrowDesc
End Property
Public Property Get pBorrowBgYear() As String
   pBorrowBgYear = mBorrowBgYear
End Property
Public Property Get pDocDate() As String
   pDocDate = mDocDate
End Property

Public Property Get pDocNo() As String
   pDocNo = mDocNo
End Property
Public Property Get pBorrowId() As String
   pBorrowId = mBorrowId
End Property
Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property
Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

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


Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mcGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเงินยืม", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สัญญา", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ยืม", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ตำแหน่งผู้ยืม", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่จ่ายเงินยืม", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กำหนดชำระคืนวันที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินยืม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินค้างส่งคืน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดการยืม", 4, jgexAlignLeft)
   
   m_TotalWidth = 21
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(col.count)
     
   Call mcGridEX.InitObject(grdData, mCArray, , False)

   mcGridEX.AutoSortColumn = False
   mcGridEX.NotColumnResize = True
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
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

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mcGridEX.Rebind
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
   Call SetDefaultControl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim errType As Enum_ErrorType
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If CInt(txtBudgetYear.Text) > CInt(mBudgetYear) Then
      MsgBox "ปีงบประมาณที่จ่ายเงินยืมต้องไม่มากกว่าปีงบประมาณที่ลงบัญชีออกใบเสร็จฯ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtDocNo.Text, "เลขที่สัญญาการยืมเงินทดรองจ่าย", 1, 20) Then
      mLock.UnlockUI
      If ChkSetFocus(txtDocNo) Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

      If Not AccValidate_Lengh(txtBorrowName.Text, "ชื่อผู้ยืม", 1, 100) Then
      mLock.UnlockUI
      If ChkSetFocus(txtBorrowName) Then txtBorrowName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, "วันที่เอกสาร", "ถึงวันที่", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         If ChkSetFocus(mskDate(0)) Then mskDate(0).SetFocus
      Else
         If ChkSetFocus(mskDate(1)) Then mskDate(1).SetFocus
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClickCalendar(mskDate(index))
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   cmdSelect.Enabled = A2_LstBorrowForRcp
   
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"


   Call CenterForm(Me)
   Call SetUi
   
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

Private Sub SetUi()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Set mcGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   mCancel = True
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   Call InitGrid
   i = 0
   
   Call SetSmartTextBoxProperty(txtOrgCode, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetSmartTextBoxProperty(txtDocNo, i, , , 20)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, False, eNumberOnly, 4, Align_Center)
   Call SetSmartTextBoxProperty(txtBorrowName, i, , , 100)
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   
   Call SetDefaultControl
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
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

Private Sub mskDate_Change(index As Integer)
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




Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBorrowName_Change()
On Error GoTo ErrHandle

   
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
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
   mDocNo = mCArray(row, col.doc_no)
   mBorrowId = mCArray(row, col.BORROW_ID)
   
   mDocDate = mCArray(row, col.doc_date)
   mBorrowName = mCArray(row, col.BORROW_NAME)
   mBorrowPos = mCArray(row, col.BORROW_POS)
   mDueDate = mCArray(row, col.DUE_DATE)
   mApprAmt = mCArray(row, col.APPROVE_AMT)
   mRemainAmt = mCArray(row, col.REMAIN_AMT)
   mBorrowDesc = mCArray(row, col.BORROW_DESC)
   mBorrowBgYear = mCArray(row, col.BORROW_BG_YEAR)
   
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub




Private Function A2_LstBorrowForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowcount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   
   
   A2_LstBorrowForRcp = False
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstBorrowForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      mLock.UnlockUI
      If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData


   Call cls.Init(gSaSc, columnpipe, rowcount, col.count, rcode)
      
   Call cls.SetValue(col.BORROW_ID, "BORROW_ID")
   Call cls.SetValue(col.doc_no, "DOC_NO")
   Call cls.SetValue(col.doc_date, "DOC_DATE")
   Call cls.SetValue(col.BORROW_NAME, "BORROW_NAME")
   Call cls.SetValue(col.BORROW_POS, "BORROW_POS")
   Call cls.SetValue(col.BORROW_BG_YEAR, "BORROW_BG_YEAR")
   Call cls.SetValue(col.DUE_DATE, "DUE_DATE")
   Call cls.SetValue(col.APPROVE_AMT, "APPROVE_AMT")
   Call cls.SetValue(col.REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(col.BORROW_DESC, "BORROW_DESC")
      
   For i = 0 To rowcount - 1
      ReDim pData(0 To col.count) As String
      pData(col.BORROW_ID) = cls.GetValue(col.BORROW_ID)
      pData(col.doc_no) = cls.GetValue(col.doc_no)
      pData(col.doc_date) = ThaiDate(cls.GetValue(col.doc_date))
      pData(col.BORROW_NAME) = cls.GetValue(col.BORROW_NAME)
      pData(col.BORROW_POS) = cls.GetValue(col.BORROW_POS)
      pData(col.BORROW_BG_YEAR) = cls.GetValue(col.BORROW_BG_YEAR)
      pData(col.DUE_DATE) = ThaiDate(cls.GetValue(col.DUE_DATE))
      pData(col.APPROVE_AMT) = Format_Money(cls.GetValue(col.APPROVE_AMT))
      pData(col.REMAIN_AMT) = Format_Money(cls.GetValue(col.REMAIN_AMT))
      pData(col.BORROW_DESC) = cls.GetValue(col.BORROW_DESC)
      mCArray.Add pData
   Next i
   
   
   A2_LstBorrowForRcp = True
BEFORE_EXIT:
   mcGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstBorrowForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_LstBorrowForRcp", gErrhandler.LastErrMsg
End Function



Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "L") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BORROW_NAME", txtBorrowName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
  
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub SetDefaultControl()
On Error GoTo ErrHandle
   
   txtOrgCode.Text = Format_Org(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   txtBudgetYear.Text = mBudgetYear
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub

