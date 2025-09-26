VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS625 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-28 / 1"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8325
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   8325
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1100
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   8160
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5655
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   2550
         TabIndex        =   1
         Top             =   630
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3630
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6645
         TabIndex        =   5
         Top             =   210
         Width           =   1200
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6645
         TabIndex        =   6
         Top             =   600
         Width           =   1200
      End
      Begin EMS.SmartTextBox txtF1281_NO 
         Height          =   315
         Left            =   2550
         TabIndex        =   0
         Top             =   270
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
         Height          =   315
         Index           =   1
         Left            =   4575
         TabIndex        =   3
         Top             =   630
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4320
         TabIndex        =   13
         Top             =   690
         Width           =   180
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1770
         TabIndex        =   12
         Top             =   690
         Width           =   690
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบตรวจรับเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1335
         TabIndex        =   11
         Top             =   330
         Width           =   1125
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   8
      Top             =   5085
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7005
      TabIndex        =   9
      Top             =   5085
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3744
      Left            =   60
      TabIndex        =   7
      Top             =   1200
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   6615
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS625.frx":0000
      FormatStyle(2)  =   "frmEMSS625.frx":015C
      FormatStyle(3)  =   "frmEMSS625.frx":020C
      FormatStyle(4)  =   "frmEMSS625.frx":02C0
      FormatStyle(5)  =   "frmEMSS625.frx":0398
      FormatStyle(6)  =   "frmEMSS625.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS625.frx":0530
   End
End
Attribute VB_Name = "frmEMSS625"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS625"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-28 / 1"
Private Const SCREEN_ID = "EMSS625"

Private mSTATUS As String
Private mF128_ID As String
Private mF1281_NO As String
Private mF1281_DATE As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private m_lMousePointer As Long
Private iModeOld As Enum_ScrMode
Private m_blnChoose As Boolean

Private lost_focus_doc_no As String

Private Enum COL
    C_F128_ID = 0
    C_F1281_NO
    C_F1281_DATE
    C_STATUS_DESC
    C_STATUS
    C_COUNT
End Enum

Public Property Let lSTATUS(pData As String)
   mSTATUS = pData
End Property

Public Property Get Choose() As String
   Choose = m_blnChoose
End Property

Public Property Get gF128_ID() As String
   gF128_ID = mF128_ID
End Property

Public Property Get gF1281_NO() As String
   gF1281_NO = mF1281_NO
End Property

Public Property Get gF1281_DATE() As String
   gF1281_DATE = mF1281_DATE
End Property

Public Property Get gSTATUS() As String
   gSTATUS = mSTATUS
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearField
   cmdChoose.Enabled = False
   mLock.UnlockUI
   txtF1281_NO.SetFocus
   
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
   
      If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
         'Set frmEMSS625 = Nothing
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

Private Sub cmdClose_Click()
   
   Unload Me
   
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If lost_focus_doc_no <> "" Then lost_focus_doc_no = ""
   
   Call ClickCalendar(mskDate(Index))
   
   If grdData.ItemCount > 0 Then
      cmdChoose.Enabled = False
      Call GridRebind(0)
   End If
      
   If mskDate(Index).Text <> "__/__/____" Then
       If Not mLock Is Nothing Then mLock.UnlockUI
       mskDate(Index).SetFocus
   End If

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

Private Function Validate() As Boolean
On Error GoTo ErrHandle
Dim enErrType As Enum_ErrorType

Validate = False
   
   If ((Trim$(txtF1281_NO.Text) = "") And (Trim$(mskDate(0).Text) = gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate)) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call ClearField
      txtF1281_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtF1281_NO.Text) <> "" Then
      If Len(txtF1281_NO.Text) > 20 Then
           Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบของใบตรวจรับเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
           mLock.UnlockUI
           Call ClearField
           txtF1281_NO.SetFocus
           GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(mskDate(0).Text <> gConstMskDate) Then
      If Not Validate_Date(mskDate(0).Text) Then
         mLock.UnlockUI
         Call CtrlSetFocus(mskDate(0))
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(mskDate(1).Text <> gConstMskDate) Then
      If Not Validate_Date(mskDate(1).Text) Then
         mLock.UnlockUI
         Call CtrlSetFocus(mskDate(1))
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not EmsValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่จัดทำ (จาก)", "วันที่จัดทำ (ถึง)", , , , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrType)
      GoTo BEFORE_EXIT
   End If
   
   Validate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
  
   If Not Validate Then GoTo BEFORE_EXIT
   
   If MySearchClick Then
      If grdData.Enabled Then
         If grdData.ItemCount > 0 Then
            mLock.UnlockUI
            grdData.SetFocus
            grdData.row = 1
            cmdChoose.Enabled = True
         End If
      End If
   Else
      Call GridRebind(0)
      mLock.UnlockUI
      txtF1281_NO.SetFocus
   End If
   
   lost_focus_doc_no = Trim$(txtF1281_NO.Text)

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
   Call mLock.init(Me)
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   cmdChoose.Enabled = False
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
   Set frmEMSS624 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F128_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบตรวจรับเลขที่", 5, jgexAlignLeft) 'F1281_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter) 'F1281_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter) 'STATUS_DESC
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 0, jgexAlignCenter, , , False) 'STATUS
                                                                  
   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(COL.C_COUNT)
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
         'Set frmEMSS625 = Nothing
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
   Call GridRebind(0)
   cmdChoose.Enabled = False
   lost_focus_doc_no = ""

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Sub ClearField_ExceptDate()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   Call GridRebind(0)
   cmdChoose.Enabled = False
   lost_focus_doc_no = ""

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_ExceptDate")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   mCArray.Clear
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

Dim sF1281_NO As String
Dim sF1281_NO_LIKE As String
Dim sREQ_TYPE As String
Dim sS_DOC_DATE As String
Dim sE_DOC_DATE As String
Dim sBudget_Type As String
Dim sStatus As String
Dim sORG_ID As String
Dim sUSER_NAME As String
Dim blnFlagOverLimitRows As Boolean

Dim out_F128_ID As String
Dim out_F1281_NO As String
Dim out_F1281_DATE As String
Dim out_status As String

Dim lng_F128_ID As Long
Dim lng_F1281_NO As Long
Dim lng_F1281_DATE As Long
Dim lng_STATUS As Long
Dim blnEOF As Boolean

Dim pData() As String
Dim i As Long

   MySearchClick = False
      
   sF1281_NO_LIKE = "N"
   'sSTATUS = "N"
   sBudget_Type = gCurrBudgetEquipType
   sUSER_NAME = gUser.UserName
   sORG_ID = gUser.Org_ID

   sF1281_NO = Trim$(txtF1281_NO.Text)
   
   If Trim$(mskDate(0).Text) = gConstMskDate Then
      sS_DOC_DATE = ""
   Else
      sS_DOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   End If

   If Trim$(mskDate(1).Text) = gConstMskDate Then
      If Trim$(mskDate(0).Text) <> gConstMskDate Then
         sE_DOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
      Else
         sE_DOC_DATE = ""
      End If
      
   Else
      sE_DOC_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))
   End If
   
   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If sF1281_NO <> "" Then
      Call ReplaceStarWithPercent(sF1281_NO, sF1281_NO_LIKE)
      If Not SASDAddVar(gSASc, pSASD, "F1281_NO", sF1281_NO) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "F1281_NO_LIKE", sF1281_NO_LIKE) Then GoTo BEFORE_EXIT

   If sS_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "S_DOC_DATE", sS_DOC_DATE) Then GoTo BEFORE_EXIT
   End If

   If sE_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", sE_DOC_DATE) Then GoTo BEFORE_EXIT
   End If

   If sBudget_Type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sORG_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   End If

   If sStatus <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If
   
   If sUSER_NAME <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   End If
   
    If Not CallService(gSASc, "E6_LstF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

      blnFlagOverLimitRows = True
   
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   mCArray.Clear
   
   sData = SASDGetValue(gSASc, rcode, row_count)
   RowCount = val(sData)
      
   out_F128_ID = SASDGetValue(gSASc, rcode, "F128_ID")
   out_F1281_NO = SASDGetValue(gSASc, rcode, "F1281_NO")
   out_F1281_DATE = SASDGetValue(gSASc, rcode, "F1281_DATE")
   out_status = SASDGetValue(gSASc, rcode, "STATUS")
      
   ReDim pData(COL.C_COUNT - 1) As String
      
   lng_F128_ID = 1: lng_F1281_NO = 1
   lng_F1281_DATE = 1: lng_STATUS = 1
      
   For i = 0 To RowCount - 1
                  
      pData(COL.C_F128_ID) = Trim$(GetParam(out_F128_ID, lng_F128_ID, blnEOF))
      pData(COL.C_F1281_NO) = Trim$(GetParam(out_F1281_NO, lng_F1281_NO, blnEOF))
      pData(COL.C_F1281_DATE) = BCDate(Trim$(GetParam(out_F1281_DATE, lng_F1281_DATE, blnEOF)))
      sStatus = Trim$(GetParam(out_status, lng_STATUS, blnEOF))
      If (sStatus = "Y") Then
            pData(COL.C_STATUS_DESC) = "ตรวจรับแล้ว"
      Else
            pData(COL.C_STATUS_DESC) = "ยังไม่ตรวจรับ "
      End If
      
      pData(COL.C_STATUS) = sStatus
            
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
      'Set frmEMSS624 = Nothing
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
   
   mF128_ID = mCArray.data(grdData.RowIndex(grdData.row), COL.C_F128_ID)
   mF1281_NO = mCArray.data(grdData.RowIndex(grdData.row), COL.C_F1281_NO)
   mF1281_DATE = mCArray.data(grdData.RowIndex(grdData.row), COL.C_F1281_DATE)
   mSTATUS = mCArray.data(grdData.RowIndex(grdData.row), COL.C_STATUS)
      
   m_blnChoose = True
   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
Dim OldmskDate As String
Dim obj As control
      
'   If lost_focus_doc_no <> "" Then
'      lost_focus_doc_no = ""
''      For Each obj In Me
''         If TypeOf obj Is SmartTextBox Then
''            obj.Text = ""
''         End If
''      Next
''      Call GridRebind(0)
''      cmdChoose.Enabled = False
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281_NO_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearField_ExceptDate
      mLock.UnlockUI
      txtF1281_NO.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

