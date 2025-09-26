VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS308s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลตรวจนับเงินคงเหลือสิ้นวัน [ACCS308s]"
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9075
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7110
   ScaleWidth      =   9075
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   795
      Left            =   45
      TabIndex        =   9
      Top             =   30
      Width           =   8985
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   7500
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   0
         Left            =   2910
         Picture         =   "frmACCS308s.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   1
         Left            =   4920
         Picture         =   "frmACCS308s.frx":0700
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6120
         TabIndex        =   4
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   315
         Left            =   8910
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   990
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1725
         TabIndex        =   0
         Top             =   300
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3735
         TabIndex        =   2
         Top             =   300
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจนับเงิน"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   255
         TabIndex        =   12
         Top             =   330
         Width           =   1410
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   3225
         TabIndex        =   11
         Top             =   330
         Width           =   420
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   7
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7672
      TabIndex        =   8
      Top             =   6680
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5700
      Left            =   67
      TabIndex        =   6
      Top             =   880
      Width           =   8940
      _ExtentX        =   15769
      _ExtentY        =   10054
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS308s.frx":0E00
      FormatStyle(2)  =   "frmACCS308s.frx":0F5C
      FormatStyle(3)  =   "frmACCS308s.frx":100C
      FormatStyle(4)  =   "frmACCS308s.frx":10C0
      FormatStyle(5)  =   "frmACCS308s.frx":1198
      FormatStyle(6)  =   "frmACCS308s.frx":1250
      ImageCount      =   0
      PrinterProperties=   "frmACCS308s.frx":1330
   End
End
Attribute VB_Name = "frmACCS308s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS308s"
Private Const SCREEN_ID = "ACCS308s"
Private Const TITLE_NAME = "ข้อมูลตรวจนับเงินคงเหลือสิ้นวัน"

Private Const CA_CHECK_DATE_FROM As Integer = 0
Private Const CA_CHECK_DATE_TO As String = 1

Private CountAct As Long

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Private m_CANCEL As Boolean
Private mCheck_id As String
Private mCheck_date As String
Private mSys_cash_amt As String
Private mSys_cheque_qty As String
Private mSys_cheque_amt As String



Private Enum COL
   CHECK_DATE = 0
   SYS_CASH_AMT
   SYS_CHEQUE_QTY
   SYS_CHEQUE_AMT
   AMT
   CHECK_ID
   count
   
End Enum
Dim blnEOF As Boolean

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   grdData.Enabled = False
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next obj

   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   

   mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      Call MyChooseClick
      m_CANCEL = False
      Unload Me
   End If

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strCode As String

   MyChooseClick = False

   mCheck_id = Trim$(mCArray(grdData.row, COL.CHECK_ID))
   mCheck_date = Trim$(mCArray(grdData.row, COL.CHECK_DATE))
   mSys_cash_amt = Trim$(mCArray(grdData.row, COL.SYS_CASH_AMT))
   mSys_cheque_qty = Trim$(mCArray(grdData.row, COL.SYS_CHEQUE_QTY))
   mSys_cheque_amt = Trim$(mCArray(grdData.row, COL.SYS_CHEQUE_AMT))

   MyChooseClick = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   m_CANCEL = True
'   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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


   If LoadData() Then
      mLock.UnlockUI
      grdData.Enabled = True
      cmdChoose.Enabled = True
      mCGridEX.Grid.SetFocus
   Else
      mCArray.Clear
      mCGridEX.Rebind
      grdData.Enabled = False
      cmdChoose.Enabled = False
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






Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   grdData.Enabled = False
   cmdChoose.Enabled = False
   m_CANCEL = True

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
Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate.Item(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินสด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเช็ค", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินตามเช็ค", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 3, jgexAlignRight)
   
   m_TotalWidth = 15
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim sOrgID As String
Dim cls As clsPipeData
Dim dSYS_CASH_AMT As Double
Dim dSYS_CHEQUE_AMT As Double
Dim sAMT As Double
      
   LoadData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   sOrgID = gUser.ORG_ID
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_DATE_FROM", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_SrhMoneyCheckDaily", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.CHECK_DATE, "CHECK_DATE")
   Call cls.SetValue(COL.SYS_CASH_AMT, "SYS_CASH_AMT")
   Call cls.SetValue(COL.SYS_CHEQUE_QTY, "SYS_CHEQUE_QTY")
   Call cls.SetValue(COL.SYS_CHEQUE_AMT, "SYS_CHEQUE_AMT")
   Call cls.SetValue(COL.CHECK_ID, "CHECK_ID")

   mCArray.Clear
   ReDim pData(COL.count) As String
   For i = 0 To rowCount - 1
   

      pData(COL.CHECK_DATE) = ThaiDate(cls.GetValue(COL.CHECK_DATE))
      pData(COL.SYS_CASH_AMT) = Format_Number(cls.GetValue(COL.SYS_CASH_AMT))
      pData(COL.SYS_CHEQUE_QTY) = Format_Number(cls.GetValue(COL.SYS_CHEQUE_QTY), 0)
      pData(COL.SYS_CHEQUE_AMT) = Format_Number(cls.GetValue(COL.SYS_CHEQUE_AMT))
      
      dSYS_CASH_AMT = val(Format(Trim$(pData(COL.SYS_CASH_AMT)), "####.#0"))
      dSYS_CHEQUE_AMT = val(Format(Trim$(pData(COL.SYS_CHEQUE_AMT)), "####.#0"))
      sAMT = dSYS_CASH_AMT + dSYS_CHEQUE_AMT
      
      pData(COL.AMT) = Format_Number(str$(sAMT))

      pData(COL.CHECK_ID) = cls.GetValue(COL.CHECK_ID)
      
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
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim enErrType As Enum_ErrorType

   ValidateData = False
   
'   If Not Validate_Date(mskDate(0).Text, False, , "วันที่", , False) Then
'      mLock.UnlockUI
'      If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not Validate_Date(mskDate(1).Text, False, , "วันที่ (ถึง)", , False) Then
'      mLock.UnlockUI
'      If mskDate(1).Visible And mskDate(1).Enabled Then mskDate(1).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not Validate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, "วันที่(จาก) ", "วันที่ (ถึง) ") Then
'      mLock.UnlockUI
'      If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If mskDate(0).Text <> gConstMskDate And mskDate(1).Text = gConstMskDate Then
'      mskDate(1).Text = mskDate(0).Text
'   End If
'
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_CHECK_DATE_FROM), mskDate(CA_CHECK_DATE_TO), "วันที่ตรวจนับเงิน (จาก)", "วันที่ตรวจนับเงิน (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_CHECK_DATE_FROM).Enabled Then
               mskDate(CA_CHECK_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_CHECK_DATE_TO).Enabled Then
               mskDate(CA_CHECK_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

   
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS308s = Nothing
   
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

   If mCArray.ItemCount > 0 Then
      Call MyChooseClick
      m_CANCEL = False
      Unload Me
   End If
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Public Property Get gCHECK_ID() As String
   gCHECK_ID = mCheck_id
End Property
Public Property Get gCHECK_DATE() As String
   gCHECK_DATE = mCheck_date
End Property
Public Property Get SelectCancel() As Boolean
   SelectCancel = m_CANCEL
End Property

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))
   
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
