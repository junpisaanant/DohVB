VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS371 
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
      Height          =   1485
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
         Height          =   1095
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   9700
         Begin VB.ComboBox cboDocStatus 
            Height          =   315
            Left            =   1650
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   510
            Width           =   1965
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1650
            TabIndex        =   21
            Top             =   120
            Width           =   1575
            _ExtentX        =   2778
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
            Left            =   8625
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   510
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   6045
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   510
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6045
            Style           =   1  'Graphical
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   120
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8625
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   120
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   7395
            TabIndex        =   11
            Top             =   120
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
            Left            =   4800
            TabIndex        =   14
            Top             =   120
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
            Left            =   7395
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   4800
            TabIndex        =   18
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   3
            Left            =   7095
            TabIndex        =   20
            Top             =   510
            Width           =   255
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับโอน"
            Height          =   195
            Index           =   2
            Left            =   3930
            TabIndex        =   19
            Top             =   510
            Width           =   795
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จัดทำ"
            Height          =   195
            Index           =   0
            Left            =   4035
            TabIndex        =   13
            Top             =   120
            Width           =   690
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   1
            Left            =   7095
            TabIndex        =   12
            Top             =   120
            Width           =   255
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   1110
            TabIndex        =   8
            Top             =   540
            Width           =   465
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบโอนเลขที่"
            Height          =   195
            Left            =   735
            TabIndex        =   7
            Top             =   120
            Width           =   840
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   360
      Left            =   10320
      TabIndex        =   1
      Top             =   6630
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4815
      Left            =   60
      TabIndex        =   0
      Top             =   1635
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   8493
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
      Column(1)       =   "frmEMSS371.frx":0000
      Column(2)       =   "frmEMSS371.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS371.frx":016C
      FormatStyle(2)  =   "frmEMSS371.frx":024C
      FormatStyle(3)  =   "frmEMSS371.frx":03A8
      FormatStyle(4)  =   "frmEMSS371.frx":0458
      FormatStyle(5)  =   "frmEMSS371.frx":050C
      FormatStyle(6)  =   "frmEMSS371.frx":05E4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS371.frx":069C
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
Attribute VB_Name = "frmEMSS371"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS371"
Private Const SCREEN_ID = "EMSS371"
Private Const FORM_TITLE = "สืบค้นการโอน-รับโอนน้ำมันหล่อลื่น"
Private mLock As clsLockUI

Private Const CONST_COL_COUNT = 8

Private Const CONST_DOC_NO = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_TRANS_DATE = 2
Private Const CONST_REC_DATE = 3
Private Const CONST_FROM_DESC = 4
Private Const CONST_TO_DESC = 5
Private Const CONST_Doc_Status = 6
Private Const CONST_PETROL_TRANSFER_ID = 7

Private Const CONST_TRANS_DOC_STATUS_O = "O"    'จัดทำเอกสาร
Private Const CONST_TRANS_DOC_STATUS_S = "S"    'ยืนยันการโอน
Private Const CONST_TRANS_DOC_STATUS_C = "C"    'รับโอนแล้ว

Private Const CONST_TRANS_DOC_STATUS_DESC_O = "จัดทำเอกสาร"
Private Const CONST_TRANS_DOC_STATUS_DESC_S = "ยืนยันการโอน"
Private Const CONST_TRANS_DOC_STATUS_DESC_C = "รับโอนแล้ว"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mPetrolControlID As String
Private mDocNO As String
Private mDocDateFrom As String
Private mDocDateTo As String
Private mStatus As String
Private mTransDateFrom As String
Private mTransDateTo As String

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
   Set frmEMSS371 = Nothing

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
   
   If Not SearchPetrolTransfer Then
      ctlPrintFile.Enabled = False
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
   Me.Enabled = True
   If mskDate(Index).Enabled Then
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
      pCondition = pCondition & separateChar & "ใบโอนเลขที่ " & mDocNO
      separateChar = ", "
   End If
   
   If mDocDateFrom <> gConstMskDate Then
      pCondition = pCondition & separateChar & "วันที่จัดทำ " & mDocDateFrom
      If mDocDateTo <> gConstMskDate Then
         pCondition = pCondition & separateChar & " ถึง " & mDocDateTo
      End If
      separateChar = ", "
   End If
   
   If mTransDateFrom <> gConstMskDate Then
      pCondition = pCondition & separateChar & "วันที่รับโอน " & mTransDateFrom
      If mTransDateTo <> gConstMskDate Then
         pCondition = pCondition & separateChar & " ถึง " & mTransDateTo
      End If
      separateChar = ", "
   End If
   
   If GetLenght(mStatus) <> 0 Then
      pCondition = pCondition & separateChar & "สถานะ " & DecodeDocStatus(mStatus)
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
   ctlPrintFile.HeaderFormat = "^18|^10|^10|^10|^20|^20|^12|^0;"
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
   cboDocStatus.AddItem "จัดทำเอกสาร"
   cboDocStatus.AddItem "ยืนยันการโอน"
   cboDocStatus.AddItem "รับโอนแล้ว"
   cboDocStatus.AddItem "ทั้งหมด"
   cboDocStatus.listindex = 3
    
   ctlPrintFile.Enabled = False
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
   cboDocStatus.TabIndex = Index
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
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่การโอน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับโอน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จาก", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึง", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_TRANSFER_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 23

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.ColumnAutoResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function SearchPetrolTransfer() As Boolean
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

   SearchPetrolTransfer = False
   
   strServiceName = "E3_SrhPetrolTransfer"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "A") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", Trim$(mPetrolControlID)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Trim$(mskDate(0).Text <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_DATE_FROM", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(mskDate(1).Text <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_DATE_TO", DateDMY2YMD(Trim$(mskDate(1).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
    If Trim$(mskDate(2).Text <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, lngSin, "REC_DATE_FROM", DateDMY2YMD(Trim$(mskDate(2).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(mskDate(3).Text <> gConstMskDate) Then
      If Not SASDAddVar(gSASc, lngSin, "REC_DATE_TO", DateDMY2YMD(Trim$(mskDate(3).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", EncodeDocStatus(cboDocStatus.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", "T") Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_PETROL_TRANSFER_ID, "PETROL_TRANSFER_ID")
      Call .SetValue(CONST_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_TRANS_DATE, "TRANS_DATE")
      Call .SetValue(CONST_REC_DATE, "REC_DATE")
      Call .SetValue(CONST_FROM_DESC, "FROM_DESC")
      Call .SetValue(CONST_TO_DESC, "TO_DESC")
      Call .SetValue(CONST_Doc_Status, "DOC_STATUS")
      
      mCArray.Clear
      
      For i = 0 To lngRowCount - 1
         pData(CONST_PETROL_TRANSFER_ID) = .GetValue(CONST_PETROL_TRANSFER_ID)
         pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
         pData(CONST_DOC_DATE) = UserDateToThai(.GetValue(CONST_DOC_DATE))
         pData(CONST_TRANS_DATE) = UserDateToThai(.GetValue(CONST_TRANS_DATE))
         pData(CONST_REC_DATE) = UserDateToThai(.GetValue(CONST_REC_DATE))
         pData(CONST_FROM_DESC) = .GetValue(CONST_FROM_DESC)
         pData(CONST_TO_DESC) = .GetValue(CONST_TO_DESC)
         pData(CONST_Doc_Status) = DecodeDocStatus(.GetValue(CONST_Doc_Status))
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   mDocNO = Trim$(txtDocNo.Text)
   mDocDateFrom = mskDate(0).Text
   mDocDateTo = mskDate(1).Text
   mStatus = EncodeDocStatus(cboDocStatus.listindex)
   mTransDateFrom = mskDate(2).Text
   mTransDateTo = mskDate(3).Text
   
   ctlPrintFile.Enabled = True
   
   SearchPetrolTransfer = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPetrolTransfer")
   err.Raise gErrhandler.LastErrNo, "SearchPetrolTransfer", gErrhandler.LastErrMsg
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
      Me.Enabled = True
      If txtDocNo.Enabled Then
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
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่รับโอน (จาก) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(3), "วันที่รับโอน (ถึง) ", False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(2).Text, mskDate(3).Text, "วันที่รับโอน (จาก) ", "วันที่รับโอน (ถึง) ") Then
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name, , False) Then
      Me.Enabled = True
      If obj.Enabled And obj.Visible Then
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

Private Function EncodeDocStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeDocStatus = CONST_TRANS_DOC_STATUS_O
      Case 1
         EncodeDocStatus = CONST_TRANS_DOC_STATUS_S
      Case 2
         EncodeDocStatus = CONST_TRANS_DOC_STATUS_C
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
      Case CONST_TRANS_DOC_STATUS_O
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_O
      Case CONST_TRANS_DOC_STATUS_S
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_S
      Case CONST_TRANS_DOC_STATUS_C
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_C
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
   
   ctlPrintFile.Enabled = False
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub
