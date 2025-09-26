VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS622 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-01"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8400
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   9
      Top             =   60
      Width           =   8295
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2775
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4800
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   365
         Left            =   6825
         TabIndex        =   4
         Top             =   270
         Width           =   1250
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   365
         Left            =   6825
         TabIndex        =   5
         Top             =   675
         Width           =   1250
      End
      Begin EMS.SmartTextBox txtf101_no 
         Height          =   315
         Left            =   1695
         TabIndex        =   0
         Top             =   320
         Width           =   1635
         _ExtentX        =   2884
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
         Left            =   1695
         TabIndex        =   2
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
         Left            =   3720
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
      Begin EMS.SmartTextBox txtSubject 
         Height          =   315
         Left            =   5175
         TabIndex        =   1
         Top             =   320
         Width           =   1455
         _ExtentX        =   2566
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
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เรื่องขออนุมัติซื้อ/จ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3660
         TabIndex        =   15
         Top             =   380
         Width           =   1440
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   915
         TabIndex        =   14
         Top             =   728
         Width           =   690
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3465
         TabIndex        =   13
         Top             =   728
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ / ขอจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   105
         TabIndex        =   10
         Top             =   380
         Width           =   1515
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   365
      Left            =   60
      TabIndex        =   7
      Top             =   5385
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   365
      Left            =   7095
      TabIndex        =   8
      Top             =   5385
      Width           =   1230
   End
   Begin GridEX20.GridEX GridEx1 
      Height          =   4020
      Left            =   60
      TabIndex        =   6
      Top             =   1260
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   7091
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
      FormatStyle(1)  =   "frmEMSS622.frx":0000
      FormatStyle(2)  =   "frmEMSS622.frx":015C
      FormatStyle(3)  =   "frmEMSS622.frx":020C
      FormatStyle(4)  =   "frmEMSS622.frx":02C0
      FormatStyle(5)  =   "frmEMSS622.frx":0398
      FormatStyle(6)  =   "frmEMSS622.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS622.frx":0530
   End
End
Attribute VB_Name = "frmEMSS622"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*****************************************************************
'Copyright (C) 2003, Program Thai Co., Ltd.
'Screen Name     : EMSS622.c
'Created Date    : 16/02/2004 11:00:00
'Created By      : Taweewat Soontronpitiarun
'Service Version : 1.0.0
'History:
'******************************************************************

Option Explicit
Private Const MODULE_NAME = "frmEMSS622"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-01"
Private Const SCREEN_ID = "EMSS622"

Dim mCArray As CgrdArray
Dim mCGridEX As CGridEX
Private mLock As clsLockUI
Private mblnCmdOK As Boolean
Public mLogin As Boolean
Private mServiceName As String
Private mDOC_STATUS As String
Private mPROCURE_METHOD As String
Private mDATA_FLAG As String
Private mREQ_STATUS  As String

Private Const CONST_COL_COUNT = 10
Private Const CONST_F101_NO = 0
Private Const CONST_SUBJECT = 1
Private Const CONST_F101_DATE = 2
Private Const CONST_TOT_AMOUNT = 3
Private Const CONST_REQ_TYPE = 4
Private Const CONST_F101_ID = 5
Private Const CONST_DOC_STATUS = 6
Private Const CONST_VAT_TYPE = 7
Private Const CONST_EXPECT_DATE = 8
Private Const CONST_EXPECT_DATE_TYPE = 9

Private mF101_ID As String
Private mF101_NO As String
Private mF101_Date As String
Private mReq_type As String
Private mTot_Amount As String
Private mFlagForF128 As String
Private mEXPECT_DATE As String
Private mEXPECT_DATE_TYPE As String

Private pSASD As Long
Private rcode As Long
Private RowCount As Long
Private sData As String
Private sSERVICE_OPTION As String
Private pData() As String
Private pCode As String
Private pMsg As String
Private lost_focus_doc_no As String

Private lost_subject As String

Private m622_vat_rate As String


Public Property Get gF101_ID() As String
   gF101_ID = mF101_ID
End Property

Public Property Get gF101_NO() As String
   gF101_NO = mF101_NO
End Property

Public Property Get gF101_Date() As String
   gF101_Date = mF101_Date
End Property

Public Property Get gTot_Amount() As String
   gTot_Amount = mTot_Amount
End Property

Public Property Get gREQ_TYPE() As String
   gREQ_TYPE = mReq_type
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Public Property Get gEXPECT_DATE() As String
   gEXPECT_DATE = mEXPECT_DATE
End Property

Public Property Get gEXPECT_DATE_TYPE() As String
   gEXPECT_DATE_TYPE = mEXPECT_DATE_TYPE
End Property

Public Property Let lDOC_STATUS(pData As String)
   mDOC_STATUS = pData
End Property
Public Property Let lPROCURE_METHOD(pData As String)
   mPROCURE_METHOD = pData
End Property
Public Property Let lDATA_FLAG(pData As String)
   mDATA_FLAG = pData
End Property
Public Property Let lREQ_STATUS(pData As String)
   mREQ_STATUS = pData
End Property

Public Property Let gFLAG_FOR_F128(value As String)
   mFlagForF128 = value
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call ClearField
   mCArray.Clear
   mCGridEX.DataClear
   mCGridEX.Rebind
   cmdChoose.Enabled = False
   mLock.UnlockUI
   txtf101_no.SetFocus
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
     
     If Not mLock.lockUI Then
      Exit Sub
   End If
   If Choose_ToDB Then
      mblnCmdOK = True
      Me.Hide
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

Private Function Choose_ToDB() As Boolean
On Error GoTo ErrHandle
   Choose_ToDB = False
   If Not GridEx1.RowCount > 0 Then GoTo BEFORE_EXIT
   mF101_ID = mCArray.data(GridEx1.RowIndex(GridEx1.row), CONST_F101_ID)
   mF101_NO = mCArray.data(GridEx1.RowIndex(GridEx1.row), CONST_F101_NO)
   mF101_Date = mCArray.data(GridEx1.RowIndex(GridEx1.row), CONST_F101_DATE)
   mReq_type = mCArray.data(GridEx1.RowIndex(GridEx1.row), CONST_REQ_TYPE)
   mTot_Amount = mCArray.data(GridEx1.RowIndex(GridEx1.row), CONST_TOT_AMOUNT)
   mDOC_STATUS = mCArray.data(GridEx1.RowIndex(GridEx1.row), CONST_DOC_STATUS)
   mEXPECT_DATE = mCArray.data(GridEx1.RowIndex(GridEx1.row), CONST_EXPECT_DATE)
   mEXPECT_DATE_TYPE = mCArray.data(GridEx1.RowIndex(GridEx1.row), CONST_EXPECT_DATE_TYPE)
   Choose_ToDB = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Choose_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   mblnCmdOK = False
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then lost_focus_doc_no = ""
   
   Call ClickCalendar(mskDate(Index))
   
   If GridEx1.ItemCount > 0 Then
      cmdChoose.Enabled = False
      Call GridRebind(0)
   End If
      
   If mskDate(Index).Text <> "__/__/____" Then
       If Not mLock Is Nothing Then mLock.UnlockUI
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim Errcode As Long
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not Search_ToDB(Errcode) Then GoTo BEFORE_EXIT 'Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
   If GridEx1.Enabled Then
   mLock.UnlockUI
   If GridEx1.ItemCount > 0 Then
      GridEx1.SetFocus
      GridEx1.row = 1
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
      Call ClearField
      txtf101_no.SetFocus
   End If
End If

lost_focus_doc_no = Trim$(txtf101_no.Text)
lost_subject = Trim$(txtSubject.Text)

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
Private Function Search_ToDB(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim sF101_NO As String, sSubject As String
Dim sF101_Like As String, sSubject_Like As String
Dim sS_date As String, sE_date As String
Dim i As Long
Dim blnCondition As Boolean
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

Dim dblVAT_RATE As Double
Dim strTEMP As String

Search_ToDB = False
mCArray.Clear
mCGridEX.DataClear
   sF101_NO = Trim$(txtf101_no.Text)
   sSubject = Trim$(txtSubject.Text)
   sS_date = Trim$(mskDate(0).Text)
   sE_date = Trim$(mskDate(1).Text)
blnCondition = False
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not sF101_NO = "" Then
   Call ReplaceStarWithPercent(sF101_NO, sF101_Like)
   If Not SASDAddVar(gSASc, pSASD, "F101_NO", sF101_NO) Then GoTo BEFORE_EXIT
Else
   sF101_Like = "N"
End If
If Not SASDAddVar(gSASc, pSASD, "F101_NO_LIKE", sF101_Like) Then GoTo BEFORE_EXIT

If Not sSubject = "" Then
   Call ReplaceStarWithPercent(sSubject, sSubject_Like)
   If Not SASDAddVar(gSASc, pSASD, "SUBJECT", sSubject) Then GoTo BEFORE_EXIT
Else
   sSubject_Like = "N"
End If
If Not SASDAddVar(gSASc, pSASD, "SUBJECT_LIKE", sSubject_Like) Then GoTo BEFORE_EXIT


If Not sS_date = gConstMskDate Then
   If Not SASDAddVar(gSASc, pSASD, "S_DOC_DATE", DateDMY2YMD(sS_date)) Then GoTo BEFORE_EXIT
   
   If sE_date = gConstMskDate Then
      sE_date = sS_date
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", DateDMY2YMD(sE_date)) Then GoTo BEFORE_EXIT
   ElseIf Not sE_date = gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", DateDMY2YMD(sE_date)) Then GoTo BEFORE_EXIT
   End If
End If

If Not sF101_NO = "" Or Not sSubject = "" Or Not sS_date = "" Or Not sE_date = "" Then
   blnCondition = True
End If
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not blnCondition Then
    Call MsgBox(GetMsg(Require_Condition), vbExclamation)
    blnCondition = False
    GoTo BEFORE_EXIT
End If
If mDOC_STATUS <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", mDOC_STATUS) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
If mPROCURE_METHOD <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_METHOD", mPROCURE_METHOD) Then GoTo BEFORE_EXIT
End If
If mDATA_FLAG <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "DATA_FLAG", mDATA_FLAG) Then GoTo BEFORE_EXIT
End If
If mREQ_STATUS <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", mREQ_STATUS) Then GoTo BEFORE_EXIT
End If

If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_F128", mFlagForF128) Then GoTo BEFORE_EXIT

' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'mServiceName = "E6_LstF101"
'rcode = gSASc.CallService(mServiceName, pSASD, 180)
'
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
''   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
If Not CallService(gSASc, "E6_LstF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'******************* NEW CODE BY TAWEEWAT 28/04/2004****************************
'Check data
 If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'Output Data
lngRowCount = SASDGetValue(gSASc, rcode, row_count)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
ReDim pDataReturn(lngColCount - 1) As String
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To lngRowCount - 1
   Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
   pData(CONST_F101_ID) = pDataReturn(0)
   pData(CONST_F101_NO) = pDataReturn(1)
   pData(CONST_F101_DATE) = UserDateToThai(pDataReturn(6))
   pData(CONST_SUBJECT) = pDataReturn(2)
   pData(CONST_REQ_TYPE) = pDataReturn(3)
   pData(CONST_TOT_AMOUNT) = pDataReturn(7)
   pData(CONST_EXPECT_DATE) = pDataReturn(12)
   pData(CONST_EXPECT_DATE_TYPE) = pDataReturn(13)
   
   
''   '08/04/2548
''   If Trim$(pDataReturn(7)) <> "" Then
''      dblVAT_RATE = ((CDbl(pDataReturn(7)) * CDbl(m622_vat_rate)) / 100)
''      pData(CONST_TOT_AMOUNT) = CStr(CDbl(pDataReturn(7)) + dblVAT_RATE)
''   Else
''      pData(CONST_TOT_AMOUNT) = pDataReturn(7)
''   End If
''   '08/04/2548
   
   pData(CONST_DOC_STATUS) = pDataReturn(8)
   strTEMP = pDataReturn(9)
   
   '18/04/2548
   If strTEMP = "N" Then
      pData(CONST_VAT_TYPE) = "ไม่อยู่ในระบบ VAT"
   ElseIf strTEMP = "E" Then
      pData(CONST_VAT_TYPE) = "ราคาไม่รวม VAT"
   Else
      pData(CONST_VAT_TYPE) = "ราคารวม VAT"
   End If
   '18/04/2548
   
   mCArray.Add pData
Next i

'******************* OLD CODE ****************************
'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) = RET_DATA_NOT_FOUND Then
'   mCGridEx.Rebind
'   Search_ToDB = True
'   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
'Rowcount = val(sData)
'ReDim pData(CONST_COL_COUNT - 1) As String
'
'For i = 0 To Rowcount - 1
'
'   pData(CONST_F101_ID) = SASDGetValue_Array(gSASc, rcode, "F101_ID", i)
'   pData(CONST_F101_NO) = SASDGetValue_Array(gSASc, rcode, "F101_NO", i)
'   pData(CONST_F101_DATE) = ThaiDate(SASDGetValue_Array(gSASc, rcode, "F101_DATE", i))
'   pData(CONST_SUBJECT) = SASDGetValue_Array(gSASc, rcode, "SUBJECT", i)
'   pData(CONST_REQ_TYPE) = SASDGetValue_Array(gSASc, rcode, "REQ_TYPE", i)
'   pData(CONST_TOT_AMOUNT) = SASDGetValue_Array(gSASc, rcode, "TOT_AMOUNT", i)
'   pData(CONST_DOC_STATUS) = SASDGetValue_Array(gSASc, rcode, "DOC_STATUS", i)
'
'   mCArray.Add pData
'
'Next

mCGridEX.Rebind
Search_ToDB = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Search_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Search_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call SetButton_UI
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   cmdChoose.Enabled = False
   mskDate(0) = gConstMskDate
   mskDate(1) = gConstMskDate
   mblnCmdOK = False
   
   Call Get_Vat
   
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

Private Sub SetButton_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_UI")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridEx1, True, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบขอซื้อ / ขอจ้าง", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เรื่องขออนุมัติซื้อ / ขอจ้าง", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงิน", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท VAT", 2, jgexAlignLeft)

m_TotalWidth = 11
   
Call CrateGrid(GridEx1, m_GXColumns, m_TotalWidth)
       GridEx1.Columns(1).Width = 1650
       GridEx1.Columns(2).Width = 1875
       GridEx1.Columns(3).Width = 1215
       GridEx1.Columns(4).Width = 1590
       GridEx1.Columns(5).Width = 0
       GridEx1.Columns(6).Width = 0
       GridEx1.Columns(7).Width = 0
       GridEx1.Columns(8).Width = 1590
       
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEX.InitObject(GridEx1, mCArray, , False)
'
mCGridEX.ColumnFormat(CONST_F101_NO + 1) = cfNone
mCGridEX.ColumnFormat(CONST_SUBJECT + 1) = cfNone
mCGridEX.ColumnFormat(CONST_F101_DATE + 1) = cfNone
mCGridEX.ColumnFormat(CONST_TOT_AMOUNT + 1) = cfNumberFloat
mCGridEX.ColumnFormat(CONST_REQ_TYPE + 1) = cfNone
mCGridEX.ColumnFormat(CONST_F101_ID + 1) = cfNone
mCGridEX.ColumnFormat(CONST_DOC_STATUS + 1) = cfNone



'
mCGridEX.AutoSortColumn = False
mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub GridEx1_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
mLock.UnlockUI
Call cmdChoose_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEx1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub GridEx1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   KeyCode = 0
   mLock.UnlockUI
   Call cmdChoose_Click
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEx1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
Dim OldmskDate As String
Dim obj As control
      
'   If lost_focus_doc_no <> "" Or lost_subject <> "" Then
'      lost_focus_doc_no = ""
'      lost_subject = ""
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

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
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
   lost_subject = ""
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
   lost_subject = ""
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

   GridEx1.ItemCount = Item
   GridEx1.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
   
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim enErrType As Enum_ErrorType
   
   ValidateData = False
   
   If ((Trim$(txtf101_no.Text) = "") And (Trim$(txtSubject.Text) = "") And (Trim$(mskDate(0).Text) = gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate)) Then
      Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtf101_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtf101_no.Text) <> "" Then
      If Len(txtf101_no.Text) > 20 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบเลขที่ใบขอซื้อ / ขอจ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call ClearField
         txtf101_no.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not EmsValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่จัดทำ (จาก)", "วันที่จัดทำ (ถึง)", , , , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrType)
      GoTo BEFORE_EXIT
   End If
   

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub txtF101_No_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
            
      If GridEx1.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtf101_no.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtf101_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSubject_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      
      If GridEx1.ItemCount > 0 Then
         cmdChoose.Enabled = False
         Call GridRebind(0)
      End If
      
      mLock.UnlockUI
      txtSubject.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSubject_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function Get_Vat() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sVAT_DATE As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

   Get_Vat = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetVat", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   'OUTPUT
   m622_vat_rate = gSASc.SASDGetValue(rcode, "VAT_RATE")
   
   Get_Vat = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Vat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
