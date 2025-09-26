VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS724 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารการรับคืนอะไหล่"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7725
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   7725
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   7575
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2805
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4830
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6060
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6060
         TabIndex        =   6
         Top             =   600
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDOC_NO 
         Height          =   315
         Left            =   1710
         TabIndex        =   0
         Top             =   285
         Width           =   1815
         _ExtentX        =   3201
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1725
         TabIndex        =   1
         Top             =   675
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   3750
         TabIndex        =   3
         Top             =   675
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   945
         TabIndex        =   13
         Top             =   690
         Width           =   690
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3495
         TabIndex        =   12
         Top             =   720
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   765
         TabIndex        =   11
         Top             =   285
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   8
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6420
      TabIndex        =   9
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4065
      Left            =   60
      TabIndex        =   7
      Top             =   1275
      Width           =   7590
      _ExtentX        =   13388
      _ExtentY        =   7170
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS724.frx":0000
      FormatStyle(2)  =   "frmEMSS724.frx":015C
      FormatStyle(3)  =   "frmEMSS724.frx":020C
      FormatStyle(4)  =   "frmEMSS724.frx":02C0
      FormatStyle(5)  =   "frmEMSS724.frx":0398
      FormatStyle(6)  =   "frmEMSS724.frx":0450
      FormatStyle(7)  =   "frmEMSS724.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS724.frx":0550
   End
End
Attribute VB_Name = "frmEMSS724"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS724"
Private Const FORM_TITLE = "ค้นหาเอกสารการรับคืนอะไหล่"
Private Const SCREEN_ID = "EMSS724"

Private Const CONST_COL_COUNT = 5
Private Const CONST_PART_RETURN_ID = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_BUDGET_YEAR = 3
Private Const CONST_RETURN_NAME = 4

Private mPART_RETURN_ID As String
Private mDOC_NO As String
Private mDOC_DATE As String
Private mBUDGET_YEAR As String
Private mRETURN_NAME As String
Private mFromSearch As Boolean

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private m_lMousePointer As Long
Private iModeOld As Enum_ScrMode
Private m_blnChoose As Boolean

Private lost_focus_txtdoc_no As String
Private lost_focus_mskDateFrom As String
Private lost_focus_mskDateTo As String

Public Property Let FromSearch(bFromSearch As Boolean)
   mFromSearch = bFromSearch
End Property

Public Property Get Choose() As String
   Choose = m_blnChoose
End Property

Public Property Get gPART_RETURN_ID() As String
   gPART_RETURN_ID = mPART_RETURN_ID
End Property
Public Property Get gDOC_NO() As String
   gDOC_NO = mDOC_NO
End Property
Public Property Get gDOC_DATE() As String
   gDOC_DATE = mDOC_DATE
End Property
Public Property Get gBUDGET_YEAR() As String
   gBUDGET_YEAR = mBUDGET_YEAR
End Property
Public Property Get gRETURN_NAME() As String
   gRETURN_NAME = mRETURN_NAME
End Property


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   cmdChoose.enabled = False
   If txtDOC_NO.Visible And txtDOC_NO.enabled Then
      mLock.UnlockUI
      txtDOC_NO.SetFocus
   End If
   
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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
         'Set frmEMSS724 = Nothing
      End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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
Dim sCompare As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If ((Trim$(txtDOC_NO.Text) = "") And (Trim$(mskDate(0).Text) = gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate)) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call ClearField
      txtDOC_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDOC_NO.Text) <> "" Then
      If Len(txtDOC_NO.Text) > 20 Then
           Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบของเอกสารเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
           mLock.UnlockUI
           Call ClearField
           txtDOC_NO.SetFocus
           GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(mskDate(0).Text <> gConstMskDate) Then
      If Not Validate_Date(mskDate(0).Text, True, , "วันที่จัดทำ", , False) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If Trim$(mskDate(1).Text <> gConstMskDate) Then
      
      If Not Validate_Date(mskDate(1).Text, True, , "ถึงวันที่", , False) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      sCompare = DateCompare(Trim$(mskDate(0).Text), Trim$(mskDate(1).Text))
      
      If sCompare < 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลวันที่จัดทำน้อยกว่าวันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call ClearField
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If MySearchClick Then
      
      Call SaveValue
   
      If grdData.enabled Then
         If grdData.ItemCount > 0 Then
         
            cmdChoose.enabled = True
         
            mLock.UnlockUI
            grdData.SetFocus
            grdData.row = 1
         End If
      End If
   Else
      Call ClearField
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
'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   cmdChoose.enabled = False
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault
   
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
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   Screen.MousePointer = vbDefault
   Set frmEMSS724 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่เอกสาร", 0, jgexAlignCenter, , , False) 'PART_RETURN_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 5, jgexAlignLeft) 'DOC_MO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำเอกสาร", 6, jgexAlignCenter)  'DOC_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 6, jgexAlignCenter)  'BUDGET_YEAR
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้คืน", 7, jgexAlignLeft) 'RETURN_NAME
                                                                  
   m_TotalWidth = 24

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
         'Set frmEMSS724 = Nothing
      End If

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


Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   For Each obj In Me
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next
   Call ClearValue
   Call GridRebind(0)
   
   If cmdChoose.enabled Then
      cmdChoose.enabled = False
   End If

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SaveValue()
On Error GoTo ErrHandle
   
   lost_focus_txtdoc_no = Trim$(txtDOC_NO.Text)
   lost_focus_mskDateFrom = mskDate(0).Text
   lost_focus_mskDateTo = mskDate(1).Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveValue")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearValue()
On Error GoTo ErrHandle
   
   lost_focus_txtdoc_no = ""
   lost_focus_mskDateFrom = ""
   lost_focus_mskDateTo = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearValue")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   Err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String

Dim sDOC_NO As String
Dim sDOC_NO_LIKE As String
Dim sS_DOC_DATE As String
Dim sE_DOC_DATE As String
Dim sBUDGET_TYPE As String
Dim sStatus As String
Dim sORG_ID As String
Dim sUSER_NAME As String
Dim blnFlagOverLimitRows As Boolean

Dim out_PART_RETURN_ID As String
Dim out_DOC_NO As String
Dim out_DOC_DATE As String
Dim out_BUDGET_YEAR As String
Dim out_RETURN_NAME As String

Dim lng_PART_RETURN_ID As Long
Dim lng_DOC_NO As Long
Dim lng_DOC_DATE As Long
Dim lng_BUDGET_YEAR As Long
Dim lng_RETURN_NAME As Long
Dim blnEOF As Boolean

Dim pData() As String
Dim i As Long

   MySearchClick = False
      
   sDOC_NO_LIKE = "N"
   sBUDGET_TYPE = gCurrBudgetEquipType
   sUSER_NAME = gUser.UserName
   sORG_ID = gUser.Org_ID

   sDOC_NO = Trim$(txtDOC_NO.Text)
   
   If Trim$(mskDate(0).Text) = gConstMskDate Then
      sS_DOC_DATE = ""
   Else
      sS_DOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   End If

   If Trim$(mskDate(1).Text) = gConstMskDate Then
      sE_DOC_DATE = ""
   Else
      sE_DOC_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))
   End If
   
   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If sDOC_NO <> "" Then
'      Call ReplaceStarWithPercent(sDOC_NO, sDOC_NO_LIKE)
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", sDOC_NO_LIKE) Then GoTo BEFORE_EXIT

   If sS_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "S_DOC_DATE", sS_DOC_DATE) Then GoTo BEFORE_EXIT
   End If

   If sE_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", sE_DOC_DATE) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   
   If mFromSearch Then
      If Not SASDAddVar(gSASc, pSASD, "RETURN_TYPE", "A") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "RETURN_TYPE", RETURN_TYPE_P) Then GoTo BEFORE_EXIT
   End If
      
   
   'Call Service
'   rcode = gSASc.CallService("E7_LstReturn", pSASD, 60)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_LstReturn", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

      blnFlagOverLimitRows = True
   
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   mCArray.Clear
   
   sData = SASDGetValue(gSASc, rcode, ROW_COUNT)
   RowCount = val(sData)
      
   out_PART_RETURN_ID = SASDGetValue(gSASc, rcode, "PART_RETURN_ID")
   out_DOC_NO = SASDGetValue(gSASc, rcode, "DOC_NO")
   out_DOC_DATE = SASDGetValue(gSASc, rcode, "DOC_DATE")
   out_BUDGET_YEAR = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
   out_RETURN_NAME = SASDGetValue(gSASc, rcode, "RETURN_NAME")
         
   ReDim pData(CONST_COL_COUNT - 1) As String
      
   lng_PART_RETURN_ID = 1: lng_DOC_NO = 1
   lng_DOC_DATE = 1: lng_BUDGET_YEAR = 1
   lng_RETURN_NAME = 1
      
   For i = 0 To RowCount - 1
                  
      pData(CONST_PART_RETURN_ID) = Trim$(GetParam(out_PART_RETURN_ID, lng_PART_RETURN_ID, blnEOF))
      pData(CONST_DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(CONST_DOC_DATE) = ThaiDate(Trim$(GetParam(out_DOC_DATE, lng_DOC_DATE, blnEOF)))
      pData(CONST_BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      pData(CONST_RETURN_NAME) = Trim$(GetParam(out_RETURN_NAME, lng_RETURN_NAME, blnEOF))
           
      mCArray.Add pData
   Next i
 

   mCGridEx.Rebind
   MySearchClick = True

   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & RowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If

   Call gSASc.SASDFree(pSASD)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = vbKeyReturn Then
      KeyCode = 0
      Call MyChooseClick
      Me.Hide
      'Set frmEMSS724 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   mPART_RETURN_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_RETURN_ID)
   mDOC_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOC_NO)
   mDOC_DATE = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOC_DATE)
   mBUDGET_YEAR = mCArray.data(grdData.RowIndex(grdData.row), CONST_BUDGET_YEAR)
   mRETURN_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_RETURN_NAME)
      
   m_blnChoose = True
   MyChooseClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
Dim strTEMP As String

   If index = 0 Then
      If lost_focus_mskDateFrom <> "" Then
         strTEMP = mskDate(0).Text
         lost_focus_mskDateFrom = ""
         Call ClearField
         mskDate(0).Text = strTEMP
      End If
   ElseIf index = 1 Then
      If lost_focus_mskDateTo <> "" Then
         strTEMP = mskDate(1).Text
         lost_focus_mskDateTo = ""
         Call ClearField
         mskDate(1).Text = strTEMP
      End If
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

Private Sub txtDOC_NO_Change()
On Error GoTo ErrHandle
   If lost_focus_txtdoc_no <> "" Then
      lost_focus_txtdoc_no = ""
      Call ClearField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDOC_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

