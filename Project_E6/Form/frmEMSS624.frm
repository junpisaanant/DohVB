VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS624 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-28"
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
      Begin EMS.SmartTextBox txtF128_NO 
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
         Caption         =   "ใบสั่งซื้อ / สั่งจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   165
         TabIndex        =   11
         Top             =   285
         Width           =   1485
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS624.frx":0000
      FormatStyle(2)  =   "frmEMSS624.frx":015C
      FormatStyle(3)  =   "frmEMSS624.frx":020C
      FormatStyle(4)  =   "frmEMSS624.frx":02C0
      FormatStyle(5)  =   "frmEMSS624.frx":0398
      FormatStyle(6)  =   "frmEMSS624.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS624.frx":0530
   End
End
Attribute VB_Name = "frmEMSS624"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS624"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-28"
Private Const SCREEN_ID = "EMSS624"

Private Const CONST_COL_COUNT = 13
Private Const CONST_F128_ID = 0
Private Const CONST_F128_NO = 1
Private Const CONST_F128_DATE = 2
Private Const CONST_SUPPLIER_ID = 3
Private Const CONST_SUPPLIER_CODE = 4
Private Const CONST_SUPPLIER_NAME = 5
Private Const CONST_REQ_TYPE = 6
Private Const CONST_PROCURE_METHOD = 7
Private Const CONST_DOC_STATUS = 8
Private Const CONST_VAT_TYPE = 9
Private Const CONST_VAT_RATE = 10
Private Const CONST_REQ_TYPE_NAME = 11
Private Const CONST_AMOUNT = 12

Private mSTATUS As String
Private mF128_ID As String
Private mF128_NO As String
Private mF128_DATE As String
Private mSUPPLIER_ID As String
Private mSUPPLIER_CODE As String
Private mSUPPLIER_NAME As String
Private mReq_type As String
Private mPROCURE_METHOD As String
Private mDOC_STATUS As String
Private mVAT_TYPE As String
Private mVAT_RATE As String
Private mAmount As String
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private m_lMousePointer As Long
Private iModeOld As Enum_ScrMode
Private m_blnChoose As Boolean
Private lost_focus_doc_no As String

Public Property Let lSTATUS(pData As String)
   mSTATUS = pData
End Property

Public Property Get Choose() As String
   Choose = m_blnChoose
End Property

Public Property Get gF128_AMOUNT() As String
   gF128_AMOUNT = mAmount
End Property
Public Property Get gF128_ID() As String
   gF128_ID = mF128_ID
End Property
Public Property Get gF128_NO() As String
   gF128_NO = mF128_NO
End Property
Public Property Get gF128_DATE() As String
   gF128_DATE = mF128_DATE
End Property
Public Property Get gSUPPLIER_ID() As String
   gSUPPLIER_ID = mSUPPLIER_ID
End Property
Public Property Get gSUPPLIER_CODE() As String
   gSUPPLIER_CODE = mSUPPLIER_CODE
End Property
Public Property Get gSUPPLIER_NAME() As String
   gSUPPLIER_NAME = mSUPPLIER_NAME
End Property
Public Property Get gREQ_TYPE() As String
   gREQ_TYPE = mReq_type
End Property
Public Property Get gPROCURE_METHOD() As String
   gPROCURE_METHOD = mPROCURE_METHOD
End Property
Public Property Get gDOC_STATUS() As String
   gDOC_STATUS = mDOC_STATUS
End Property
Public Property Get gVAT_TYPE() As String
   gVAT_TYPE = mVAT_TYPE
End Property
Public Property Get gVAT_RATE() As String
   gVAT_RATE = mVAT_RATE
End Property


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   cmdChoose.Enabled = False
   mLock.UnlockUI
   txtF128_NO.SetFocus
   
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
         'Set frmEMSS624 = Nothing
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   Dim sCompare As Long
   Dim enErrType As Enum_ErrorType
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'Validate
      If ((Trim$(txtF128_NO.Text) = "") And (Trim$(mskDate(0).Text) = gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate)) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call ClearField
      txtF128_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtF128_NO.Text) <> "" Then
      If Len(txtF128_NO.Text) > 20 Then
           Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบของใบตรวจรับเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
           mLock.UnlockUI
           Call ClearField
           txtF128_NO.SetFocus
           GoTo BEFORE_EXIT
      End If
   End If
'   If Trim$(mskDate(0).Text <> gConstMskDate) Then
'      If Not Validate_Date(mskDate(0).Text) Then
'         'Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลวันที่จัดทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      End If
'
'
'   End If
'
'
'   If Trim$(mskDate(1).Text <> gConstMskDate) Then
'
'      If Not Validate_Date(mskDate(0).Text) Then
'         'Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลวันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         'Call GetResMsg(0, "กรุณาระบุข้อมูลวันที่จัดทำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      End If
'
'      sCompare = DateCompare(Trim$(mskDate(0).Text), Trim$(mskDate(1).Text))
'
'      If sCompare < 0 Then
'         Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลวันที่จัดทำน้อยกว่าวันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         Call ClearField
'         mskDate(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If

   If Not EmsValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่จัดทำ (จาก)", "วันที่จัดทำ (ถึง)", , , , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrType)
      GoTo BEFORE_EXIT
   End If

   'End Validate
   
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
      txtF128_NO.SetFocus
   End If
   
   lost_focus_doc_no = Trim$(txtF128_NO.Text)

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
   Call InitGrid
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

Private Sub Form_Unload(CANCEL As Integer)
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F128_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสั่งซื้อสั่งจ้าง", 6, jgexAlignLeft) 'F128_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 7, jgexAlignCenter) 'F128_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'REQ_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'PROCURE_METHOD
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'DOC_STATUS
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_RATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการขอซื้อ/จ้าง", 7, jgexAlignLeft) 'REQ_TYPE_NAME
                                                                  
   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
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
         'Set frmEMSS624 = Nothing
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
      If TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   Call GridRebind(0)
   lost_focus_doc_no = ""
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   lost_focus_doc_no = ""
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_ExceptDate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String

Dim sF128_NO As String
Dim sF128_NO_LIKE As String
Dim sREQ_TYPE As String
Dim sS_DOC_DATE As String
Dim sE_DOC_DATE As String
Dim sBudget_Type As String
Dim sStatus As String
Dim sOrg_ID As String
Dim sUSER_NAME As String
Dim blnFlagOverLimitRows As Boolean

Dim out_F128_ID As String
Dim out_F128_NO As String
Dim out_F128_DATE As String
Dim out_SUPPLIER_ID As String
Dim out_SUPPLIER_CODE As String
Dim out_SUPPLIER_NAME As String
Dim out_REQ_TYPE As String
Dim out_PROCURE_METHOD As String
Dim out_DOC_STATUS As String
Dim out_VAT_TYPE As String
Dim out_VAT_RATE As String
Dim out_AMOUNT As String

Dim lng_F128_AMOUNT As Long
Dim lng_F128_ID As Long
Dim lng_F128_NO As Long
Dim lng_F128_DATE As Long
Dim lng_SUPPLIER_ID As Long
Dim lng_SUPPLIER_CODE As Long
Dim lng_SUPPLIER_NAME As Long
Dim lng_REQ_TYPE As Long
Dim lng_PROCURE_METHOD As Long
Dim lng_DOC_STATUS As Long
Dim lng_VAT_TYPE As Long
Dim lng_VAT_RATE As Long
Dim blnEOF As Boolean

Dim pData() As String
Dim i As Long

   MySearchClick = False
      
   sF128_NO_LIKE = "N"
   sStatus = mSTATUS
   sBudget_Type = gCurrBudgetEquipType
   sUSER_NAME = gUser.UserName
   sOrg_ID = gUser.Org_ID

   sF128_NO = Trim$(txtF128_NO.Text)
   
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

   If sF128_NO <> "" Then
      Call ReplaceStarWithPercent(sF128_NO, sF128_NO_LIKE)
      If Not SASDAddVar(gSASc, pSASD, "F128_NO", sF128_NO) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "F128_NO_LIKE", sF128_NO_LIKE) Then GoTo BEFORE_EXIT

   If sS_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "S_DOC_DATE", sS_DOC_DATE) Then GoTo BEFORE_EXIT
   End If

   If sE_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", sE_DOC_DATE) Then GoTo BEFORE_EXIT
   End If

   If sBudget_Type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sOrg_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   End If

   If sStatus <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If
   
   If sUSER_NAME <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   End If
   
   'Call Service
'   rcode = gSASc.CallService("E6_LstF128", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstF128", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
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
   out_F128_NO = SASDGetValue(gSASc, rcode, "F128_NO")
   out_F128_DATE = SASDGetValue(gSASc, rcode, "F128_DATE")
   out_SUPPLIER_ID = SASDGetValue(gSASc, rcode, "SUPPLIER_ID")
   out_SUPPLIER_CODE = SASDGetValue(gSASc, rcode, "SUPPLIER_CODE")
   out_SUPPLIER_NAME = SASDGetValue(gSASc, rcode, "SUPPLIER_NAME")
   out_REQ_TYPE = SASDGetValue(gSASc, rcode, "REQ_TYPE")
   out_PROCURE_METHOD = SASDGetValue(gSASc, rcode, "PROCURE_METHOD")
   out_DOC_STATUS = SASDGetValue(gSASc, rcode, "DOC_STATUS")
   out_VAT_TYPE = SASDGetValue(gSASc, rcode, "VAT_TYPE")
   out_VAT_RATE = SASDGetValue(gSASc, rcode, "VAT_RATE")
   out_AMOUNT = SASDGetValue(gSASc, rcode, "TOT_AMOUNT")
   ReDim pData(CONST_COL_COUNT - 1) As String
      
   lng_F128_ID = 1: lng_F128_NO = 1
   lng_F128_DATE = 1: lng_SUPPLIER_ID = 1
   lng_SUPPLIER_CODE = 1: lng_SUPPLIER_NAME = 1
   lng_REQ_TYPE = 1: lng_PROCURE_METHOD = 1
   lng_DOC_STATUS = 1: lng_VAT_TYPE = 1
   lng_VAT_RATE = 1: lng_F128_AMOUNT = 1
   
      
   For i = 0 To RowCount - 1
                  
      pData(CONST_F128_ID) = Trim$(GetParam(out_F128_ID, lng_F128_ID, blnEOF))
      pData(CONST_F128_NO) = Trim$(GetParam(out_F128_NO, lng_F128_NO, blnEOF))
      pData(CONST_F128_DATE) = BCDate(Trim$(GetParam(out_F128_DATE, lng_F128_DATE, blnEOF)))
      pData(CONST_SUPPLIER_ID) = Trim$(GetParam(out_SUPPLIER_ID, lng_SUPPLIER_ID, blnEOF))
      pData(CONST_SUPPLIER_CODE) = Trim$(GetParam(out_SUPPLIER_CODE, lng_SUPPLIER_CODE, blnEOF))
      pData(CONST_SUPPLIER_NAME) = Trim$(GetParam(out_SUPPLIER_NAME, lng_SUPPLIER_NAME, blnEOF))
      sREQ_TYPE = Trim$(GetParam(out_REQ_TYPE, lng_REQ_TYPE, blnEOF))
      pData(CONST_REQ_TYPE) = sREQ_TYPE
      pData(CONST_PROCURE_METHOD) = Trim$(GetParam(out_PROCURE_METHOD, lng_PROCURE_METHOD, blnEOF))
      pData(CONST_DOC_STATUS) = Trim$(GetParam(out_DOC_STATUS, lng_DOC_STATUS, blnEOF))
      pData(CONST_VAT_TYPE) = Trim$(GetParam(out_VAT_TYPE, lng_VAT_TYPE, blnEOF))
      pData(CONST_VAT_RATE) = Trim$(GetParam(out_VAT_RATE, lng_VAT_RATE, blnEOF))
      pData(CONST_AMOUNT) = Trim$(GetParam(out_AMOUNT, lng_F128_AMOUNT, blnEOF))
      If sREQ_TYPE = gFlagForRepair.Repair Then
         pData(CONST_REQ_TYPE_NAME) = gFlagForRepair.RepairName
      ElseIf sREQ_TYPE = gFlagForRepair.Stock Then
         pData(CONST_REQ_TYPE_NAME) = gFlagForRepair.StockName
      ElseIf sREQ_TYPE = gFlagForRepair.Private Then
         pData(CONST_REQ_TYPE_NAME) = gFlagForRepair.PrivateName
      End If
      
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
   
   mF128_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_F128_ID)
   mF128_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_F128_NO)
   mF128_DATE = mCArray.data(grdData.RowIndex(grdData.row), CONST_F128_DATE)
   mSUPPLIER_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_SUPPLIER_ID)
   mSUPPLIER_CODE = mCArray.data(grdData.RowIndex(grdData.row), CONST_SUPPLIER_CODE)
   mSUPPLIER_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_SUPPLIER_NAME)
   mReq_type = mCArray.data(grdData.RowIndex(grdData.row), CONST_REQ_TYPE)
   mPROCURE_METHOD = mCArray.data(grdData.RowIndex(grdData.row), CONST_PROCURE_METHOD)
   mDOC_STATUS = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOC_STATUS)
   mVAT_TYPE = mCArray.data(grdData.RowIndex(grdData.row), CONST_VAT_TYPE)
   mVAT_RATE = mCArray.data(grdData.RowIndex(grdData.row), CONST_VAT_RATE)
   mAmount = mCArray.data(grdData.RowIndex(grdData.row), CONST_AMOUNT)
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

Private Sub txtF128_NO_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearField_ExceptDate
      mLock.UnlockUI
      txtF128_NO.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


