VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS623 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-22"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7725
   LinkTopic       =   "Form1"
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
      Begin VB.CheckBox chkFlag_Qualify 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ได้เลือกผู้เสนอราคาแล้ว"
         Height          =   195
         Left            =   3990
         TabIndex        =   14
         Top             =   315
         Width           =   1995
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3015
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5085
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6105
         TabIndex        =   6
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6105
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtF122_NO 
         Height          =   315
         Left            =   1965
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
         Left            =   1965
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
         Left            =   4005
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
         Left            =   1200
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
         Left            =   3720
         TabIndex        =   12
         Top             =   720
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบเปรียบเทียบราคาเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   285
         Width           =   1770
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   8
      Top             =   5475
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6420
      TabIndex        =   9
      Top             =   5475
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4110
      Left            =   60
      TabIndex        =   7
      Top             =   1275
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   7250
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
      FormatStyle(1)  =   "frmEMSS623.frx":0000
      FormatStyle(2)  =   "frmEMSS623.frx":015C
      FormatStyle(3)  =   "frmEMSS623.frx":020C
      FormatStyle(4)  =   "frmEMSS623.frx":02C0
      FormatStyle(5)  =   "frmEMSS623.frx":0398
      FormatStyle(6)  =   "frmEMSS623.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS623.frx":0530
   End
End
Attribute VB_Name = "frmEMSS623"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS623"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-22"
Private Const SCREEN_ID = "EMSS623"

Private Const CONST_COL_COUNT = 12
Private Const CONST_F122_ID = 0
Private Const CONST_F122_NO = 1
Private Const CONST_F122_DATE = 2
Private Const CONST_REQ_TYPE = 3
Private Const CONST_PROCURE_TYPE = 4
Private Const CONST_PROCURE_METHOD = 5
Private Const CONST_DOC_STATUS = 6
Private Const CONST_F101_ID = 7
Private Const CONST_REQ_TYPE_NAME = 8
Private Const CONST_F101_NO = 9
Private Const CONST_EXPECT_DATE = 10
Private Const CONST_EXPECT_DATE_TYPE = 11

Private mF122_ID As String
Private mF122_NO As String
Private mF122_DATE As String
Private mEXPECT_DATE As String
Private mEXPECT_DATE_TYPE As String
Private mReq_type As String
Private mPROCURE_TYPE As String
Private mPROCURE_METHOD As String
Private mF101_REQ_STATUS As String
Private mF101_PROCURE_METHOD As String
Private mFLAG_QUALIFY As String

Private mDOC_STATUS As String
Private mF101_ID As String
Private mF101_NO As String
Private mFlagForF128 As String

Private blnCheckBoxStatus As Boolean

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private m_lMousePointer As Long

Private iModeOld As Enum_ScrMode

Private m_blnChoose As Boolean
Private mSTATUS As String

Private lost_focus_doc_no As String

'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Let lSTATUS(pData As String)
   mSTATUS = pData
End Property
Public Property Get Choose() As String
   Choose = m_blnChoose
End Property

Public Property Get gF122_ID() As String
   gF122_ID = mF122_ID
End Property
Public Property Get gF122_NO() As String
   gF122_NO = mF122_NO
End Property

Public Property Get gF122_DATE() As String
   gF122_DATE = mF122_DATE
End Property

Public Property Get gREQ_TYPE() As String
   gREQ_TYPE = mReq_type
End Property

Public Property Get gPROCURE_TYPE() As String
   gPROCURE_TYPE = mPROCURE_TYPE
End Property

Public Property Get gPROCURE_METHOD() As String
   gPROCURE_METHOD = mPROCURE_METHOD
End Property

Public Property Get gDOC_STATUS() As String
   gDOC_STATUS = mDOC_STATUS
End Property

Public Property Get gF101_ID() As String
   gF101_ID = mF101_ID
End Property

Public Property Get gF101_NO() As String
   gF101_NO = mF101_NO
End Property

Public Property Get gEXPECT_DATE() As String
   gEXPECT_DATE = mEXPECT_DATE
End Property

Public Property Get gEXPECT_DATE_TYPE() As String
   gEXPECT_DATE_TYPE = mEXPECT_DATE_TYPE
End Property

Public Property Let ModeOld(pData As Enum_ScrMode)
   iModeOld = pData
End Property

Public Property Get ModeOld() As Enum_ScrMode
   ModeOld = iModeOld
End Property
Public Property Let lCheckBoxStatus(pData As Boolean)
   blnCheckBoxStatus = pData
End Property

Public Property Let lF101_REQ_STATUS(pData As String)
   mF101_REQ_STATUS = pData
End Property
Public Property Let lF101_PROCURE_METHOD(pData As String)
   mF101_PROCURE_METHOD = pData
End Property
Public Property Let lFLAG_QUALIFY(pData As String)
   mFLAG_QUALIFY = pData
End Property

Public Property Let gFLAG_FOR_F128(value As String)
   mFlagForF128 = value
End Property


'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
 
   Call ClearField
   mLock.UnlockUI
   txtF122_NO.SetFocus
   If chkFlag_Qualify.Enabled Then
      chkFlag_Qualify.value = 0
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
      
   If MyChooseClick Then
      Me.Hide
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

   MyChooseClick = False
   
   mF122_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_F122_ID)
   mF122_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_F122_NO)
   mF122_DATE = mCArray.data(grdData.RowIndex(grdData.row), CONST_F122_DATE)
   mReq_type = mCArray.data(grdData.RowIndex(grdData.row), CONST_REQ_TYPE)
   mPROCURE_TYPE = mCArray.data(grdData.RowIndex(grdData.row), CONST_PROCURE_TYPE)
   mPROCURE_METHOD = mCArray.data(grdData.RowIndex(grdData.row), CONST_PROCURE_METHOD)
   mDOC_STATUS = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOC_STATUS)
   mF101_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_F101_ID)
   mF101_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_F101_NO)
   mEXPECT_DATE = mCArray.data(grdData.RowIndex(grdData.row), CONST_EXPECT_DATE)
   mEXPECT_DATE_TYPE = mCArray.data(grdData.RowIndex(grdData.row), CONST_EXPECT_DATE_TYPE)
   
   m_blnChoose = True
   MyChooseClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   m_blnChoose = False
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MySearchClick Then
      If grdData.Enabled Then
         If grdData.ItemCount > 0 Then
            mLock.UnlockUI
            grdData.SetFocus
            grdData.row = 1
         End If
      End If
   Else
      Call GridRebind(0)
      'Call ClearField
      If cmdChoose.Enabled Then
         cmdChoose.Enabled = False
      End If
   End If
   
   lost_focus_doc_no = Trim$(txtF122_NO.Text)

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

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String

Dim sF122_NO As String
Dim sF122_NO_LIKE As String
Dim s_S_DOC_DATE As String
Dim s_E_DOC_DATE As String
Dim sBudget_Type As String
Dim sStatus As String
Dim sFLAG_QUALIFY As String
Dim sOrg_ID As String
Dim strTempDate As String
Dim pData() As String
Dim i As Long
Dim lngCompare As Long
Dim blnCondition As Boolean
Dim sCompare As Long
Dim sREQ_TYPE As String

   MySearchClick = False

'   '########## End of Validate ###########
   
      If (Trim$(txtF122_NO.Text) = "" And Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) = gConstMskDate) Then
         Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtF122_NO.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Not Validate_Date(mskDate(0).Text, , , "วันที่จัดทำ", , False) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Date(mskDate(1).Text, , , "วันที่ถึง", , False) Then
         mLock.UnlockUI
         Call ClearField
         mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ", "วันที่ถึง", False) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      

         

   
   
   blnCondition = False
   sF122_NO_LIKE = "N"
   sOrg_ID = gUser.Org_ID
   
   sF122_NO = Trim$(txtF122_NO.Text)
   
   If Trim$(mskDate(0).Text) = gConstMskDate Then
      If strTempDate = "" Then
         s_S_DOC_DATE = ""
      Else
         s_S_DOC_DATE = strTempDate
      End If
         
   Else
      s_S_DOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   End If
   
   If Trim$(mskDate(1).Text) = gConstMskDate Then
      If Trim$(mskDate(0).Text <> gConstMskDate) Then
         s_E_DOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
      Else
         s_E_DOC_DATE = ""
      End If
   Else
      s_E_DOC_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))
   End If
   
      
   sBudget_Type = gCurrBudgetEquipType
   sStatus = mSTATUS

   If chkFlag_Qualify.value = 0 Then
      sFLAG_QUALIFY = "N"
   ElseIf chkFlag_Qualify.value = 1 Then
      sFLAG_QUALIFY = "Y"
   End If
   
   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If sF122_NO <> "" Then
      Call ReplaceStarWithPercent(sF122_NO, sF122_NO_LIKE)
      If Not SASDAddVar(gSASc, pSASD, "F122_NO", sF122_NO) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "F122_NO_LIKE", sF122_NO_LIKE) Then GoTo BEFORE_EXIT
     
   If s_S_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "S_DOC_DATE", s_S_DOC_DATE) Then GoTo BEFORE_EXIT
   End If
   
   If s_E_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", s_E_DOC_DATE) Then GoTo BEFORE_EXIT
   End If
   
   If sBudget_Type <> "" Then
      blnCondition = True
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sStatus <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If
   
   If sFLAG_QUALIFY <> "" Then
      blnCondition = True
      If Not SASDAddVar(gSASc, pSASD, "FLAG_QUALIFY", sFLAG_QUALIFY) Then GoTo BEFORE_EXIT
   End If
   
   If sOrg_ID <> "" Then
      blnCondition = True
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not blnCondition Then
       Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
       GoTo BEFORE_EXIT
   End If
   
   
   If mF101_REQ_STATUS <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F101_REQ_STATUS", mF101_REQ_STATUS) Then GoTo BEFORE_EXIT
   End If
   
   If mF101_PROCURE_METHOD <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F101_PROCURE_METHOD", mF101_PROCURE_METHOD) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_F128", mFlagForF128) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSASc, "E6_LstF122", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   
   If Not SASDShow_Return_Get(gSASc, lngOutCode) Then
      mLock.UnlockUI
      txtF122_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(lngOutCode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_F122_ID) = gSASc.SASDGetValue(lngOutCode, "F122_ID" & "[" & i & "]")
      pData(CONST_F122_NO) = gSASc.SASDGetValue(lngOutCode, "F122_NO" & "[" & i & "]")
      pData(CONST_F122_DATE) = ThaiDate(gSASc.SASDGetValue(lngOutCode, "F122_DATE" & "[" & i & "]"))
      sREQ_TYPE = gSASc.SASDGetValue(lngOutCode, "REQ_TYPE" & "[" & i & "]")
      pData(CONST_REQ_TYPE) = sREQ_TYPE
      pData(CONST_PROCURE_TYPE) = gSASc.SASDGetValue(lngOutCode, "PROCURE_TYPE" & "[" & i & "]")
      pData(CONST_PROCURE_METHOD) = gSASc.SASDGetValue(lngOutCode, "PROCURE_METHOD" & "[" & i & "]")
      pData(CONST_DOC_STATUS) = gSASc.SASDGetValue(lngOutCode, "DOC_STATUS" & "[" & i & "]")
      pData(CONST_F101_ID) = gSASc.SASDGetValue(lngOutCode, "F101_ID" & "[" & i & "]")
      pData(CONST_F101_NO) = gSASc.SASDGetValue(lngOutCode, "F101_NO" & "[" & i & "]")
      pData(CONST_EXPECT_DATE) = gSASc.SASDGetValue(lngOutCode, "EXPECT_DATE" & "[" & i & "]")
      pData(CONST_EXPECT_DATE_TYPE) = gSASc.SASDGetValue(lngOutCode, "EXPECT_DATE_TYPE" & "[" & i & "]")
      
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

   If grdData.Rowcount <> 0 Then
      cmdChoose.Enabled = True
   End If

   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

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
   
   If blnCheckBoxStatus Then
      chkFlag_Qualify.value = 1
      chkFlag_Qualify.Enabled = False
   End If
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   cmdChoose.Enabled = False
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault
   If mFLAG_QUALIFY <> "" Then
      chkFlag_Qualify.Enabled = False
      chkFlag_Qualify.value = "1"
   End If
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
   Set frmEMSS623 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



'------------------------------------------------------------------------------------------------
'                                           Grid_Event
'------------------------------------------------------------------------------------------------
Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If gGrdHitTest Then
      If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
      End If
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
Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = vbKeyReturn Then
      KeyCode = 0
      Call MyChooseClick
      Me.Hide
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

Private Sub grdData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not grdData.HitTest(X, Y) = jgexHTColumnHeader Then
      gGrdHitTest = True
   Else
      gGrdHitTest = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next obj
   For Each obj In Me
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next obj
   If chkFlag_Qualify.Enabled Then
      chkFlag_Qualify.value = 0
   End If
   Call GridRebind(0)
   lost_focus_doc_no = ""
   cmdChoose.Enabled = False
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
   Next obj
   If chkFlag_Qualify.Enabled Then
      chkFlag_Qualify.value = 0
   End If
   Call GridRebind(0)
   lost_focus_doc_no = ""
   cmdChoose.Enabled = False
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_ExceptDate")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเปรียบเทียบราคา", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 7, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการขอซื้อ/จ้าง", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   'mCGridEx.ColumnFormat(CONST_SUP_CODE + 1) = cfNone
   'mCGridEx.ColumnFormat(CONST_SUP_NAME + 1) = cfNone
   'mCGridEx.ColumnFormat(CONST_STATUS + 1) = cfNone
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub txtF122_no_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearField_ExceptDate
      mLock.UnlockUI
      If chkFlag_Qualify.Enabled Then
         chkFlag_Qualify.value = 0
      End If
      txtF122_NO.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF122_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


