VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS399 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7095
   ClientLeft      =   630
   ClientTop       =   1485
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   1515
      Left            =   60
      TabIndex        =   3
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9960
         TabIndex        =   5
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9960
         TabIndex        =   4
         Top             =   600
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1065
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   9700
         Begin VB.ComboBox cboDocStatus 
            Height          =   315
            Left            =   1530
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   510
            Width           =   1965
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1530
            TabIndex        =   20
            Top             =   120
            Width           =   2925
            _ExtentX        =   5159
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Index           =   3
            Left            =   9045
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   510
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   6855
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   510
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6855
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   150
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   9045
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   150
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   7815
            TabIndex        =   10
            Top             =   150
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   5610
            TabIndex        =   13
            Top             =   150
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   7815
            TabIndex        =   16
            Top             =   510
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   5610
            TabIndex        =   17
            Top             =   510
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   990
            TabIndex        =   22
            Top             =   510
            Width           =   465
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   3
            Left            =   7515
            TabIndex        =   19
            Top             =   510
            Width           =   255
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับบันทึกปรับยอดจ่าย"
            Height          =   195
            Index           =   2
            Left            =   3720
            TabIndex        =   18
            Top             =   510
            Width           =   1815
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จัดทำ"
            Height          =   195
            Index           =   0
            Left            =   4845
            TabIndex        =   12
            Top             =   150
            Width           =   690
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   1
            Left            =   7515
            TabIndex        =   11
            Top             =   150
            Width           =   255
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "การปรับยอดเลขที่"
            Height          =   195
            Left            =   225
            TabIndex        =   7
            Top             =   120
            Width           =   1230
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   330
      Left            =   10320
      TabIndex        =   1
      Top             =   6630
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4785
      Left            =   60
      TabIndex        =   0
      Top             =   1635
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   8440
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS399.frx":0000
      Column(2)       =   "frmEMSS399.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS399.frx":016C
      FormatStyle(2)  =   "frmEMSS399.frx":024C
      FormatStyle(3)  =   "frmEMSS399.frx":03A8
      FormatStyle(4)  =   "frmEMSS399.frx":0458
      FormatStyle(5)  =   "frmEMSS399.frx":050C
      FormatStyle(6)  =   "frmEMSS399.frx":05E4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS399.frx":069C
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   6555
      Width           =   7995
      _ExtentX        =   14102
      _ExtentY        =   873
   End
End
Attribute VB_Name = "frmEMSS399"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS399"
Private Const SCREEN_ID = "EMSS399"
Private Const FORM_TITLE = "สืบค้นการปรับยอดจ่าย"
Private mLock As clsLockUI




Private Const CONST_ADJ_DOC_STATUS_O = "O"   'จัดทำเอกสาร
Private Const CONST_ADJ_DOC_STATUS_C = "C"   'รับแล้ว

Private Const CONST_ADJ_DOC_STATUS_DESC_O = "จัดทำเอกสาร"
Private Const CONST_ADJ_DOC_STATUS_DESC_C = "ยืนยันการปรับยอด"



Private Const CONST_DOC_NO = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_ADJ_DATE = 2
Private Const CONST_REMARK = 3
Private Const CONST_STATUS = 4
Private Const CONST_COL_COUNT = 5

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mDocNO As String
Private mDocDateFrom As String
Private mDocDateTo As String
Private mReturnDateFrom As String
Private mReturnDateTo As String
Private mStatus As String
Private mPetrolControlID As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let PetrolControlID(id As String)
   mPetrolControlID = id
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = FORM_TITLE
   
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
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me)
   
   Call InitGrid
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS372 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchPetrolAdj Then
      ctlPrintFile.enabled = False
      GoTo BEFORE_EXIT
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearData
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   Me.enabled = True
   If mskDate(Index).enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim pCondition As String
   Dim separateChar As String
   
   separateChar = ""
   
   If GetLenght(mDocNO) > 0 And Trim$(mDocNO) <> "*" Then
      pCondition = pCondition & separateChar & "ใบปรับยอดจ่ายเลขที่ " & mDocNO
      separateChar = ", "
   End If
   
   If mDocDateFrom <> gConstMskDate Then
      pCondition = pCondition & separateChar & "วันที่จัดทำ " & mDocDateFrom
      If mDocDateTo <> gConstMskDate Then
         pCondition = pCondition & separateChar & " ถึง " & mDocDateTo
      End If
      separateChar = ", "
   End If
   
   If mReturnDateFrom <> gConstMskDate Then
      pCondition = pCondition & separateChar & "วันที่รับบันทึกปรับยอดจ่าย " & mReturnDateFrom
      If mReturnDateTo <> gConstMskDate Then
         pCondition = pCondition & separateChar & " ถึง " & mReturnDateTo
      End If
      separateChar = ", "
   End If
      
   If GetLenght(pCondition) = 0 Then
      pCondition = "-"
   End If
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = True
   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = FORM_TITLE
   ctlPrintFile.SCREEN_NO = mScreenNo
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   ctlPrintFile.HeaderFormat = "^20|^10|^10|^30;"
   ctlPrintFile.DataFormat = "<20|^10|^10|<30;"
   ctlPrintFile.Orientation = orPortrait
   Call ctlPrintFile.ReadyPrint
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle

   Dim i As Integer
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboDocStatus.Clear
   cboDocStatus.AddItem CONST_ADJ_DOC_STATUS_DESC_O
   cboDocStatus.AddItem CONST_ADJ_DOC_STATUS_DESC_C
   cboDocStatus.AddItem "ทั้งหมด"
   cboDocStatus.listindex = 2
   
   ctlPrintFile.enabled = False
   ctlPrintFile.SCREEN_NO = mScreenNo

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   ctlPrintFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
   txtDocNo.MaxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับยอดจ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุการสูญไป", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   
   

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   grdData.AllowEdit = False
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function SearchPetrolAdj() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim cls As clsPipeData
   Dim strTmp As String

   SearchPetrolAdj = False
   
   strServiceName = "E3_SrhPetrolTransfer"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F_DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "T_DOC_DATE", DateDMY2YMD(Trim$(mskDate(1).Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F_REC_DATE", DateDMY2YMD(Trim$(mskDate(2).Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "T_REC_DATE", DateDMY2YMD(Trim$(mskDate(3).Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", EncodeDocStatus(cboDocStatus)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", "L") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TYPE", "X") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "R") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
   If lngRetCode <> RET_OK Then GoTo BEFORE_EXIT
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_ADJ_DATE, "REC_DATE")
      Call .SetValue(CONST_REMARK, "REMARK")
      Call .SetValue(CONST_STATUS, "DOC_STATUS")
      
      mCArray.Clear
      
      For i = 0 To lngRowCount - 1
         pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
         pData(CONST_DOC_DATE) = ThaiDate(.GetValue(CONST_DOC_DATE))
         pData(CONST_ADJ_DATE) = ThaiDate(.GetValue(CONST_ADJ_DATE))
         pData(CONST_REMARK) = .GetValue(CONST_REMARK)
         pData(CONST_STATUS) = DecodeDocStatus(.GetValue(CONST_STATUS))
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   mDocNO = Trim$(txtDocNo.Text)
   mDocDateFrom = mskDate(0).Text
   mDocDateTo = mskDate(1).Text
   mReturnDateFrom = mskDate(2).Text
   mReturnDateTo = mskDate(3).Text
   
   ctlPrintFile.enabled = True
   
   SearchPetrolAdj = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPetrolAdj")
   err.Raise gErrhandler.LastErrNo, "SearchPetrolAdj", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Len(Trim$(txtDocNo.Text)) = 0 _
   And mskDate(0).Text = gConstMskDate _
   And mskDate(1).Text = gConstMskDate _
   And mskDate(2).Text = gConstMskDate _
   And mskDate(3).Text = gConstMskDate Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtDocNo.enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่จัดทำ (จาก) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(1), "วันที่จัดทำ (ถึง) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ (จาก) ", "วันที่จัดทำ (ถึง) ") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่รับคืน (จาก) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(3), "วันที่รับคืน (ถึง) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(2).Text, mskDate(3).Text, "วันที่รับคืน (จาก) ", "วันที่รับคืน (ถึง) ") Then
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name, , False) Then
      Me.enabled = True
      If obj.enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function


Private Function EncodeDocStatus(cbo As ComboBox) As String
On Error GoTo ErrHandle
   
   Select Case cbo.Text
      Case CONST_ADJ_DOC_STATUS_DESC_O
         EncodeDocStatus = CONST_ADJ_DOC_STATUS_O
      Case CONST_ADJ_DOC_STATUS_DESC_C
         EncodeDocStatus = CONST_ADJ_DOC_STATUS_C
      Case Else
         EncodeDocStatus = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeStatus")
   err.Raise gErrhandler.LastErrNo, "EncodeStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String) As String
On Error GoTo ErrHandle
   
   Select Case Status
      Case CONST_ADJ_DOC_STATUS_O
         DecodeDocStatus = CONST_ADJ_DOC_STATUS_DESC_O
      Case CONST_ADJ_DOC_STATUS_C
         DecodeDocStatus = CONST_ADJ_DOC_STATUS_DESC_C
      Case Else
         DecodeDocStatus = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = 3
      End If
   Next
   
   ctlPrintFile.enabled = False
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub
