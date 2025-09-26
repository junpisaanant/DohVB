VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB28 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6495
      Left            =   90
      TabIndex        =   2
      Top             =   180
      Width           =   11625
      Begin EMS.SmartTextBox txtCode 
         Height          =   315
         Left            =   1845
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   45
         Width           =   690
         _ExtentX        =   1217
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
      Begin GridEX20.GridEX grdData 
         Height          =   6045
         Left            =   45
         TabIndex        =   3
         Top             =   405
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   10663
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSSB28.frx":0000
         FormatStyle(2)  =   "frmEMSSB28.frx":015C
         FormatStyle(3)  =   "frmEMSSB28.frx":020C
         FormatStyle(4)  =   "frmEMSSB28.frx":02C0
         FormatStyle(5)  =   "frmEMSSB28.frx":0398
         FormatStyle(6)  =   "frmEMSSB28.frx":0450
         FormatStyle(7)  =   "frmEMSSB28.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB28.frx":0550
      End
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   2610
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   45
         Width           =   3435
         _ExtentX        =   6059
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
      Begin VB.Label lblORG 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   540
         TabIndex        =   5
         Top             =   45
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSSB28"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB28"
Private Const SCREEN_ID = "EMSSB28"
Private Const TITLE_NAME = "รายการงานค้างดำเนินการ"
Private mSCREEN_NO As String

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mfrmMainMenu As Boolean

Private WithEvents frmB05 As frmEMSSB05
Attribute frmB05.VB_VarHelpID = -1
Private WithEvents frmB08 As frmEMSSB08
Attribute frmB08.VB_VarHelpID = -1

Private Enum GCOL
   C_ORDER_NO = 0
   C_WARN_DESC
   C_WARN_DOC_NO
   C_WARN_DOC_DATE
   
   'Hide
   
   C_PART_TYPE
   C_WARN_TYPE
   C_WARN_DOC_ID
   C_COUNT
End Enum

'==================================== SUB PROGRAM ==============================
Public Property Let FrmMainMenu(val As Boolean)
   mfrmMainMenu = val
End Property

Private Sub frmB05_UnloadForm()
   Set frmB05 = Nothing
   Call LoadData
   Call SETCmdSelect
End Sub

Private Sub frmB08_UnloadForm()
   Set frmB08 = Nothing
   Call LoadData
   Call SETCmdSelect
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   Dim i As Long, lngRowCount As Long
   Dim cls As clsPipeData
   Dim pData() As String

   mCArray.Clear
   lngSin = gSaSc.SASDAlloc
   
   sServiceName = "E11_LstWarning"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   If lngRowCount = 0 Then
      LoadData = True
      GoTo BEFORE_EXIT
   End If
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_WARN_DESC, "WARN_DESC")
      Call .SetValue(GCOL.C_WARN_DOC_NO, "WARN_DOC_NO")
      Call .SetValue(GCOL.C_WARN_DOC_ID, "WARN_DOC_ID")
      Call .SetValue(GCOL.C_WARN_DOC_DATE, "WARN_DOC_DATE")
      Call .SetValue(GCOL.C_PART_TYPE, "PART_TYPE")
      Call .SetValue(GCOL.C_WARN_TYPE, "WARN_TYPE")
      
      For i = 1 To lngRowCount
         pData(GCOL.C_ORDER_NO) = FormatNumber(i, 0)
         pData(GCOL.C_WARN_DESC) = .GetValue(GCOL.C_WARN_DESC)
         pData(GCOL.C_WARN_DOC_NO) = .GetValue(GCOL.C_WARN_DOC_NO)
         pData(GCOL.C_WARN_DOC_ID) = .GetValue(GCOL.C_WARN_DOC_ID)
         pData(GCOL.C_WARN_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_WARN_DOC_DATE), True)
         pData(GCOL.C_PART_TYPE) = .GetValue(GCOL.C_PART_TYPE)
         pData(GCOL.C_WARN_TYPE) = .GetValue(GCOL.C_WARN_TYPE)
         
'         pData(GCOL.C_WARN_NAME) = GeTWarnName(CInt(pData(GCOL.C_WARN_TYPE)))

         mCArray.Add pData
      Next i
   End With

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function GeTWarnName(ByVal warnType As Long) As String
On Error GoTo ErrHandle

Select Case warnType
      Case 1
         GeTWarnName = "ดำเนินการจัดทำสัญญาซื้อขายหรือใบสังซื้อ / จ้าง (พ.1-28)"
      Case 2
         GeTWarnName = "ดำเนินการบันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
      Case 3
         GeTWarnName = "ดำเนินการบันทึกผลการประกวดราคาด้วยวิธีการทางอิเล็กทรอนิกส์"
      Case Else
         GeTWarnName = ""
End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GeTWarnName")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT GRID ======================================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 2, jgexAlignCenter)
   
   m_TotalWidth = 16
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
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

'================================== EVENT FORM ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadData
   
   txtCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtName.Text = gUser.org_name
   
   Call SETCmdSelect
   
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

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = TITLE_NAME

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

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   RaiseEvent UnloadForm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= BUTTON ================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me
   RaiseEvent UnloadForm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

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
Private Function SelectData()
On Error GoTo ErrHandle
   
   Dim frm As Form
   
   
   Select Case mCArray(grdData.row, GCOL.C_WARN_TYPE)
   
      Case "1"
            GoTo BEFORE_EXIT
      Case "2"
            Set frmB05 = New frmEMSSB05
            frmB05.LstWarnFlag = True
            frmB05.WarnDocNO = mCArray(grdData.row, GCOL.C_WARN_DOC_NO)
            Call Openform_Child(frmB05, frmMain.hwnd, True)
      Case "3"
            Set frmB08 = New frmEMSSB08
            frmB08.LstWarnFlag = True
            frmB08.WarnDocNO = mCArray(grdData.row, GCOL.C_WARN_DOC_NO)
            Call Openform_Child(frmB08, frmMain.hwnd, True)
      Case Else
            GoTo BEFORE_EXIT
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function

Private Sub SETCmdSelect()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount < 1 Then
      cmdSelect.Enabled = False
   Else
      Select Case mCArray(grdData.row, GCOL.C_WARN_TYPE)
      
         Case "1"
            cmdSelect.Enabled = False
         Case "2", "3"
            cmdSelect.Enabled = True
         Case Else
            cmdSelect.Enabled = False
      End Select
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETCmdSelect")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If
   
   Call SETCmdSelect
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

