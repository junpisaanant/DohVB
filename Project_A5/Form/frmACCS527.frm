VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS527 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ข้อมูลเงินฝากระหว่างทาง  [ACCS527]"
   ClientHeight    =   5805
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8505
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5805
   ScaleWidth      =   8505
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5805
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9495
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   240
         TabIndex        =   11
         Top             =   5280
         Width           =   1350
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   6945
         TabIndex        =   10
         Top             =   5280
         Width           =   1350
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1320
         Left            =   240
         TabIndex        =   1
         Top             =   120
         Width           =   8055
         Begin EMS.SmartTextBox txtChequeFrom 
            Height          =   315
            Left            =   1350
            TabIndex        =   14
            Top             =   270
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   10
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2475
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   697
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5115
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   697
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   6480
            TabIndex        =   3
            Top             =   697
            Width           =   1350
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   6480
            TabIndex        =   2
            Top             =   270
            Width           =   1350
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1350
            TabIndex        =   6
            Top             =   697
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
            Left            =   3990
            TabIndex        =   7
            Top             =   697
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
         Begin EMS.SmartTextBox txtChequeTo 
            Height          =   315
            Left            =   3990
            TabIndex        =   16
            Top             =   270
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   10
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
            Index           =   2
            Left            =   1350
            TabIndex        =   17
            Top             =   480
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
            Index           =   3
            Left            =   3510
            TabIndex        =   18
            Top             =   480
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   2475
            Style           =   1  'Graphical
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   480
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   4635
            Style           =   1  'Graphical
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   480
            Width           =   375
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่นำฝาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   435
            TabIndex        =   20
            Top             =   540
            Width           =   795
         End
         Begin VB.Label lblTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3180
            TabIndex        =   19
            Top             =   540
            Width           =   180
         End
         Begin VB.Label lblChequeTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3660
            TabIndex        =   15
            Top             =   330
            Width           =   180
         End
         Begin VB.Label lblChequeFrom 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   585
            TabIndex        =   13
            Top             =   330
            Width           =   645
         End
         Begin VB.Label lblDateFrom 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   9
            Top             =   750
            Width           =   600
         End
         Begin VB.Label lblDateTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3660
            TabIndex        =   8
            Top             =   750
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3660
         Left            =   240
         TabIndex        =   12
         Top             =   1545
         Width           =   8055
         _ExtentX        =   14208
         _ExtentY        =   6456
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
         FormatStyle(1)  =   "frmACCS527.frx":0000
         FormatStyle(2)  =   "frmACCS527.frx":015C
         FormatStyle(3)  =   "frmACCS527.frx":020C
         FormatStyle(4)  =   "frmACCS527.frx":02C0
         FormatStyle(5)  =   "frmACCS527.frx":0398
         FormatStyle(6)  =   "frmACCS527.frx":0450
         FormatStyle(7)  =   "frmACCS527.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS527.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS527"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS527"
Private Const SCREEN_ID = "ACCS527"
Private Const TITLE_NAME = "ข้อมูลเงินฝากระหว่างทาง"

Private Const CASH_TYPE = "C"
Private Const CHEQUE_TYPE = "Q"

Private Enum CheqeDate
   STARTDATE = 0
   endDate
   DATEFROM
   dateto
End Enum

Private Enum COL
   TRANS_DATE
   CHEQUE_DATE
   CHEQUE_NO
   ADD_SUB_LIST
   amt
   RV_CHEQUE_ID
   EX_CHEQUE_ID
   BANK_TRANS_ID
   count
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As clsLockUI
Private m_Cancel As Boolean
Private m_OPTION_STATUS As Boolean
Private m_BOOK_BANK_ID As String
Private m_MAX_YYYYMM As String
Private m_CHEQUE_ID As Long
Private m_MONEY_TYPE As String

Private m_RV_CHEQUE_ID As String
Private m_EX_CHEQUE_ID As String
Private m_BANK_TRANS_ID As String
Private m_AMT As String
Private m_CHEQUE_NO As String
Private m_CHEQUE_DATE As String
Private m_TRANS_DATE As String
Private m_ADD_SUB_LIST As String

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property

Public Property Let gMONEY_TYPE(pData As String)
   m_MONEY_TYPE = pData
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Public Property Let gBOOK_BANK_ID(pData As String)
   m_BOOK_BANK_ID = pData
End Property

Public Property Let gMAX_YYYYMM(pData As String)
    m_MAX_YYYYMM = pData
End Property

Public Property Get gRV_CHEQUE_ID() As String
   gRV_CHEQUE_ID = m_RV_CHEQUE_ID
End Property

Public Property Get gEX_CHEQUE_ID() As String
   gEX_CHEQUE_ID = m_EX_CHEQUE_ID
End Property
 
Public Property Get gBANK_TRANS_ID() As String
   gBANK_TRANS_ID = m_BANK_TRANS_ID
End Property

Public Property Get gAMT() As String
   gAMT = m_AMT
End Property

Public Property Get gCHEQUE_NO() As String
   gCHEQUE_NO = m_CHEQUE_NO
End Property

Public Property Get gCHEQUE_DATE() As String
   gCHEQUE_DATE = m_CHEQUE_DATE
End Property

Public Property Get gTRANS_DATE() As String
   gTRANS_DATE = m_TRANS_DATE
End Property

Public Property Get gADD_SUB_LIST() As String
   gADD_SUB_LIST = m_ADD_SUB_LIST
End Property

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next obj

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   If m_MONEY_TYPE = CHEQUE_TYPE Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่นำฝาก", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 2, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 7, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
      
      m_TotalWidth = 14
      Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
      
      Call mCArray.Init(COL.count)
      
   ElseIf m_MONEY_TYPE = CASH_TYPE Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่นำฝาก", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 2, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 2, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 5, jgexAlignLeft, , , True)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
      
      m_TotalWidth = 10
      Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
      
      Call mCArray.Init(COL.count)
   End If

   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle

   validateData = False
   
   If Not Validate_Date(mskDate(0).Text, False, , lblDateFrom.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , lblDateTo.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(1).Visible And mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, lblDateFrom.Caption, lblDateTo.Caption) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
    If Not Validate_Date(mskDate(2).Text, False, , lblDate.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(2).Visible And mskDate(2).Enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(3).Text, False, , lblTo.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(3).Visible And mskDate(3).Enabled Then mskDate(3).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date_FromTo(mskDate(2).Text, mskDate(3).Text, lblDate.Caption, lblTo.Caption) Then
      mLock.UnlockUI
      If mskDate(2).Visible And mskDate(2).Enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtChequeTo.Text) <> "" And Trim$(txtChequeFrom.Text) = "" Then
       Call GetResMsg(0, GetMsg(Missing_Data, lblChequeFrom.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
       mLock.UnlockUI
       If txtChequeFrom.Enabled Then txtChequeFrom.SetFocus
       GoTo BEFORE_EXIT
   End If
   
   validateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData() As String

   LoadData = False
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_TYPE", m_MONEY_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", m_BOOK_BANK_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAX_YYYYMM", m_MAX_YYYYMM) Then GoTo BEFORE_EXIT
   
   If Trim$(txtChequeFrom.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_FR", Trim$(txtChequeFrom.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtChequeTo.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_TO", Trim$(txtChequeTo.Text)) Then GoTo BEFORE_EXIT
   End If

   If mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(2).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE_FR", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(3).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE_TO", DateDMY2YMD(mskDate(3).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A5_LstChequeEnroute", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   
   ReDim pData(COL.count) As String
   
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.RV_CHEQUE_ID, "RV_CHEQUE_ID")
   Call cls.SetValue(COL.EX_CHEQUE_ID, "EX_CHEQUE_ID")
   Call cls.SetValue(COL.BANK_TRANS_ID, "BANK_TRANS_ID")
   Call cls.SetValue(COL.amt, "AMT")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.TRANS_DATE, "TRANS_DATE")
   Call cls.SetValue(COL.ADD_SUB_LIST, "ADD_SUB_LIST")
   
   For i = 0 To Rowcount - 1
      pData(COL.RV_CHEQUE_ID) = cls.GetValue(COL.RV_CHEQUE_ID)
      pData(COL.EX_CHEQUE_ID) = cls.GetValue(COL.EX_CHEQUE_ID)
      pData(COL.BANK_TRANS_ID) = cls.GetValue(COL.BANK_TRANS_ID)
      pData(COL.amt) = Format_Money(cls.GetValue(COL.amt))
      pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pData(COL.CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.CHEQUE_DATE))
      pData(COL.TRANS_DATE) = ThaiDate(cls.GetValue(COL.TRANS_DATE))
      pData(COL.ADD_SUB_LIST) = cls.GetValue(COL.ADD_SUB_LIST)
      
      mCArray.Add pData
   Next i
         
   mCGridEX.Rebind
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   If grdData.row > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdSelect.Enabled = False
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If grdData.row > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

   If Not validateData Then GoTo BEFORE_EXIT
   If Not LoadData Then
      cmdSelect.Enabled = False
   Else
      cmdSelect.Enabled = True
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   m_Cancel = False
   
   m_RV_CHEQUE_ID = mCArray.data(grdData.row, COL.RV_CHEQUE_ID)
   m_EX_CHEQUE_ID = mCArray.data(grdData.row, COL.EX_CHEQUE_ID)
   m_BANK_TRANS_ID = mCArray.data(grdData.row, COL.BANK_TRANS_ID)
   m_AMT = mCArray.data(grdData.row, COL.amt)
   m_CHEQUE_NO = mCArray.data(grdData.row, COL.CHEQUE_NO)
   m_CHEQUE_DATE = mCArray.data(grdData.row, COL.CHEQUE_DATE)
   m_TRANS_DATE = mCArray.data(grdData.row, COL.TRANS_DATE)
   m_ADD_SUB_LIST = mCArray.data(grdData.row, COL.ADD_SUB_LIST)
   
   Call DoExit
   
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
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Call initGrid
   
   cmdDate(CheqeDate.STARTDATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CheqeDate.endDate).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CheqeDate.DATEFROM).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CheqeDate.dateto).Picture = LoadResPicture("CALENDAR", 0)
   
   If m_MONEY_TYPE = CHEQUE_TYPE Then
      lblChequeFrom.Visible = True
      txtChequeFrom.Visible = True
      lblChequeTo.Visible = True
      txtChequeTo.Visible = True
      lblDateFrom.Visible = True
      mskDate(CheqeDate.STARTDATE).Visible = True
      cmdDate(CheqeDate.STARTDATE).Visible = True
      lblDateTo.Visible = True
      mskDate(CheqeDate.endDate).Visible = True
      cmdDate(CheqeDate.endDate).Visible = True
      lblDate.Visible = False
      mskDate(CheqeDate.DATEFROM).Visible = False
      cmdDate(CheqeDate.DATEFROM).Visible = False
      lblTo.Visible = False
      mskDate(CheqeDate.dateto).Visible = False
      cmdDate(CheqeDate.dateto).Visible = False
   ElseIf m_MONEY_TYPE = CASH_TYPE Then
      lblChequeFrom.Visible = False
      txtChequeFrom.Visible = False
      lblChequeTo.Visible = False
      txtChequeTo.Visible = False
      lblDateFrom.Visible = False
      mskDate(CheqeDate.STARTDATE).Visible = False
      cmdDate(CheqeDate.STARTDATE).Visible = False
      lblDateTo.Visible = False
      mskDate(CheqeDate.endDate).Visible = False
      cmdDate(CheqeDate.endDate).Visible = False
      lblDate.Visible = True
      mskDate(CheqeDate.DATEFROM).Visible = True
      cmdDate(CheqeDate.DATEFROM).Visible = True
      lblTo.Visible = True
      mskDate(CheqeDate.dateto).Visible = True
      cmdDate(CheqeDate.dateto).Visible = True
   End If
   
   cmdSelect.Enabled = False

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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   
   m_Cancel = True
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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS527 = Nothing
   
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
   
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   m_Cancel = False
   m_RV_CHEQUE_ID = mCArray.data(grdData.row, COL.RV_CHEQUE_ID)
   m_EX_CHEQUE_ID = mCArray.data(grdData.row, COL.EX_CHEQUE_ID)
   m_BANK_TRANS_ID = mCArray.data(grdData.row, COL.BANK_TRANS_ID)
   m_AMT = mCArray.data(grdData.row, COL.amt)
   m_CHEQUE_NO = mCArray.data(grdData.row, COL.CHEQUE_NO)
   m_CHEQUE_DATE = mCArray.data(grdData.row, COL.CHEQUE_DATE)
   m_TRANS_DATE = mCArray.data(grdData.row, COL.TRANS_DATE)
   m_ADD_SUB_LIST = mCArray.data(grdData.row, COL.ADD_SUB_LIST)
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   If grdData.row > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeFrom_Change()
On Error GoTo ErrHandle
   
   txtChequeTo.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   If grdData.row > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeTo_Click()
On Error GoTo ErrHandle
   
   If grdData.row > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
