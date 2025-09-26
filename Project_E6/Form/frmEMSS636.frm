VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS636 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารบันทึกงานซ่อม"
   ClientHeight    =   5775
   ClientLeft      =   2715
   ClientTop       =   4605
   ClientWidth     =   7680
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5775
   ScaleWidth      =   7680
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
         Index           =   1
         Left            =   4770
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2745
         Style           =   1  'Graphical
         TabIndex        =   2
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
         Left            =   6075
         TabIndex        =   6
         Top             =   630
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDoc_no 
         Height          =   315
         Left            =   1665
         TabIndex        =   0
         Top             =   285
         Width           =   2055
         _ExtentX        =   3625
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
      Begin MSMask.MaskEdBox txtDate 
         Height          =   300
         Index           =   0
         Left            =   1665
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
      Begin MSMask.MaskEdBox txtDate 
         Height          =   300
         Index           =   1
         Left            =   3690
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   885
         TabIndex        =   13
         Top             =   690
         Width           =   690
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   3435
         TabIndex        =   12
         Top             =   720
         Width           =   180
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "บันทึกงานซ่อมเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   210
         TabIndex        =   11
         Top             =   285
         Width           =   1365
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   8
      Top             =   5310
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6420
      TabIndex        =   9
      Top             =   5310
      Width           =   1230
   End
   Begin GridEX20.GridEX GrdEx1 
      Height          =   3930
      Left            =   60
      TabIndex        =   7
      Top             =   1275
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   6932
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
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
      FormatStyle(1)  =   "frmEMSS636.frx":0000
      FormatStyle(2)  =   "frmEMSS636.frx":015C
      FormatStyle(3)  =   "frmEMSS636.frx":020C
      FormatStyle(4)  =   "frmEMSS636.frx":02C0
      FormatStyle(5)  =   "frmEMSS636.frx":0398
      FormatStyle(6)  =   "frmEMSS636.frx":0450
      FormatStyle(7)  =   "frmEMSS636.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS636.frx":0550
   End
End
Attribute VB_Name = "frmEMSS636"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*****************************************************************
'Copyright (C) 2003, Program Thai Co., Ltd.
'Screen Name     : EMSS636
'Created Date    : 18/02/2004 11:00:00
'Created By      : Taweewat Soontronpitiarun
'Service Version : 1.0.0
'History:        : 28/04/2547 (modify output load service LstEa2 )
'******************************************************************
Option Explicit
Private Const MODULE_NAME = "frmEMSS636"
Private Const FORM_TITLE = "ค้นหาเอกสารบันทึกงานซ่อม"
Private Const SCREEN_ID = "EMSS636"
Public mLogin As Boolean
Private mLock As clsLockUI
Private mService_Private_Id As Long
Private mDOC_NO As String
Private mStart_Date As String
Private mSTATUS As String
Private mblnCmdOK As Boolean
Private mServiceName As String
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_CHECK = 0
Private Const CONST_SERVICE_PRVATE_ID = 1
Private Const CONST_DOC_NO = 2
Private Const CONST_START_DATE = 3
Private Const CONST_STATUS = 4
Private Const CONST_COL_COUNT = 5

Private lost_focus_doc_no As String

Public Property Get gColIndex_CHECK() As Integer
   gColIndex_CHECK = CONST_CHECK
End Property

Public Property Get gColIndex_SERVICE_PRVATE_ID() As Integer
   gColIndex_SERVICE_PRVATE_ID = CONST_SERVICE_PRVATE_ID
End Property
Public Property Get gColIndex_DOC_NO() As Integer
   gColIndex_DOC_NO = CONST_DOC_NO
End Property

Public Property Get gService_Private_Id() As String
   gService_Private_Id = mService_Private_Id
End Property

Public Property Get gDOC_NO() As String
   gDOC_NO = mDOC_NO
End Property

Public Property Get gStart_Date() As String
   gStart_Date = mStart_Date
End Property

Public Property Get gSTATUS() As Long
   gSTATUS = mSTATUS
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property
Public Property Let L_Status(sSTATUS As String)
   mSTATUS = sSTATUS
End Property

Public Property Get gSelectList() As CgrdArray
   Dim check As String
   Dim idx As Integer
   Dim i As Integer

   idx = 1
BEGIN_REMOVE:
   For i = idx To mCArray.ItemCount
      check = mCArray(i, 0)
      If val(check) = 0 Then
         mCArray.Remove (i)
         idx = i
         GoTo BEGIN_REMOVE
      End If
   Next
   Set gSelectList = mCArray

End Property
'
'Public Property Get gSelectList() As CgrdArray
'   Dim check As String
'   Dim idx As Integer
'   Dim i As Integer
'   Dim CArray As CgrdArray
'
'   Set CArray = New CgrdArray
'   Call CArray.init(CONST_COL_COUNT)
'
'   Dim pData() As String
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'   pData(CONST_SERVICE_PRVATE_ID) = mCArray.data(GrdEx1.RowIndex(GrdEx1.row), CONST_SERVICE_PRVATE_ID)
'   pData(CONST_DOC_NO) = mCArray.data(GrdEx1.RowIndex(GrdEx1.row), CONST_DOC_NO)
'   pData(CONST_START_DATE) = mCArray.data(GrdEx1.RowIndex(GrdEx1.row), CONST_START_DATE)
'   pData(CONST_STATUS) = mCArray.data(GrdEx1.RowIndex(GrdEx1.row), CONST_STATUS)
'   CArray.Add pData
'
'   Set gSelectList = CArray
'
'End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearField
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   cmdChoose.Enabled = False
   mLock.UnlockUI
   txtDoc_no.SetFocus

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
   Dim i As Integer
   Dim check As String

   Choose_ToDB = False
    
    For i = 1 To mCArray.ItemCount
      check = mCArray(i, 0)
      If val(check) <> 0 Then
         Choose_ToDB = True
         GoTo BEFORE_EXIT
      End If
   Next
      
'   If Not GrdEx1.RowCount > 0 Then GoTo BEFORE_EXIT
'   mService_Private_Id = mCArray.data(GrdEx1.RowIndex(GrdEx1.row), CONST_SERVICE_PRVATE_ID)
'   mDOC_NO = mCArray.data(GrdEx1.RowIndex(GrdEx1.row), CONST_DOC_NO)
'   mStart_Date = mCArray.data(GrdEx1.RowIndex(GrdEx1.row), CONST_START_DATE)
'   mSTATUS = mCArray.data(GrdEx1.RowIndex(GrdEx1.row), CONST_STATUS)
'   Choose_ToDB = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Choose_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   mblnCmdOK = False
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
   
   Call ClickCalendar(txtDate(Index))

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
If GrdEx1.Enabled Then
   mLock.UnlockUI
   If GrdEx1.ItemCount > 0 Then
      GrdEx1.SetFocus
      GrdEx1.row = 1
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
      Call ClearField
      txtDoc_no.SetFocus
   End If
End If

lost_focus_doc_no = Trim$(txtDoc_no.Text)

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
Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call SetButton_UI
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   cmdChoose.Enabled = False
   txtDate(0) = gConstMskDate
   txtDate(1) = gConstMskDate
   mblnCmdOK = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sCompare As Long
ValidateData = False

If ((Trim$(txtDoc_no.Text) = "") And (Trim$(txtDate(0).Text) = gConstMskDate) And (Trim$(txtDate(1).Text) = gConstMskDate)) Then
   Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtDoc_no.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtDoc_no.Text) <> "" Then
   If Len(txtDoc_no.Text) > 20 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่งานซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        txtDoc_no.Text = ""
        txtDoc_no.SetFocus
        GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtDate(0).Text) <> gConstMskDate Then
   If Not Validate_Date_MaskEd(txtDate(0), "รูปแบบข้อมูลวันที่", True) Then
      mLock.UnlockUI
      txtDate(0).Text = gConstMskDate
      txtDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
End If


If Trim$(txtDate(1).Text) <> gConstMskDate Then
   
   If Not Validate_Date_MaskEd(txtDate(1), "รูปแบบข้อมูลวันที่", True) Then
      mLock.UnlockUI
      txtDate(1).Text = gConstMskDate
      txtDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDate(0).Text) = gConstMskDate Then
      Call MsgBox(GetMsg(Missing_Data, "วันที่จัดทำ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   sCompare = DateCompare(Trim$(txtDate(0).Text), Trim$(txtDate(1).Text))
   If sCompare < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่เริ่มทำน้อยกว่าวันที่สิ้นสุดการทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDate(1).Text = gConstMskDate
      txtDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function Search_ToDB(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim sCode As String, sHaveLike As String
Dim sS_date As String, sE_date As String
'Dim sStatus As String
Dim i As Long
Dim blnCondition As Boolean
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

   Search_ToDB = False
   mCArray.Clear
   mCGridEx.DataClear
      sCode = Trim$(txtDoc_no.Text)
      sS_date = Trim$(txtDate(0).Text)
      sE_date = Trim$(txtDate(1).Text)
      'sStatus =
   blnCondition = False
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not sCode = "" Then
      Call ReplaceStarWithPercent(sCode, sHaveLike)
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   End If
   If Not sS_date = gConstMskDate Then
      
      If Not SASDAddVar(gSASc, pSASD, "S_DOC_DATE", DateDMY2YMD(sS_date)) Then GoTo BEFORE_EXIT
      
      If sE_date = gConstMskDate Then
         sE_date = sS_date
         If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", DateDMY2YMD(sE_date)) Then GoTo BEFORE_EXIT
      End If
   
   End If
   If Not sE_date = gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", DateDMY2YMD(sE_date)) Then GoTo BEFORE_EXIT
   End If
   If Not sCode = "" Or Not sS_date = "" Or Not sE_date = "" Then
      blnCondition = True
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT 'gCurrBudgetEquipType
   If Not mSTATUS = "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", mSTATUS) Then GoTo BEFORE_EXIT
   End If
   If Not blnCondition Then
       Call MsgBox(GetMsg(Require_Condition), vbExclamation)
       GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   mServiceName = "E6_LstEa2"
'   rcode = gSASc.CallService(mServiceName, pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   '   Call EndProgram
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstEa2", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_SERVICE_PRVATE_ID) = pDataReturn(0)
      pData(CONST_DOC_NO) = pDataReturn(1)
      pData(CONST_START_DATE) = UserDateToThai(pDataReturn(2))
      If pDataReturn(3) = gReqStatus.Approve Then
         pData(CONST_STATUS) = "อนุมัติ"
      ElseIf pDataReturn(3) = gReqStatus.Open Then
         pData(CONST_STATUS) = "รอดำเนินการจัดจ้าง"
      ElseIf pDataReturn(3) = gReqStatus.Close Then
         pData(CONST_STATUS) = "ปิด"
      ElseIf pDataReturn(3) = gReqStatus.Procument Then
         pData(CONST_STATUS) = "อยู่ระหว่างดำเนินการจัดจ้าง"
      ElseIf pDataReturn(3) = gReqStatus.CANCEL Then
         pData(CONST_STATUS) = "ยกเลิก"
      ElseIf pDataReturn(3) = gReqStatus.OverOrg Then
         pData(CONST_STATUS) = "ขอเบิกข้ามศูนย์เครื่องจักรกล"
      ElseIf pDataReturn(3) = gReqStatus.Quotation Then
         pData(CONST_STATUS) = "เปรียบเทียบราคา"
      ElseIf pDataReturn(3) = gReqStatus.Request Then
         pData(CONST_STATUS) = "ขออนุมัติวงเงิน"
      End If
      mCArray.Add pData
   Next i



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
'   pData(CONST_SERVICE_PRVATE_ID) = SASDGetValue_Array(gSASc, rcode, "SERVICE_PRIVATE_ID", i)
'   pData(CONST_DOC_NO) = SASDGetValue_Array(gSASc, rcode, "DOC_NO", i)
'   pData(CONST_START_DATE) = ThaiDate(SASDGetValue_Array(gSASc, rcode, "START_DATE", i))
'   pData(CONST_STATUS) = SASDGetValue_Array(gSASc, rcode, "STATUS", i)
'
'   mCArray.Add pData
'
'Next

mCGridEx.Rebind
Search_ToDB = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Search_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Search_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GrdEx1, False, True, True)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบบันทึกงานซ่อม", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบบันทึกงานซ่อม", 7, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
m_TotalWidth = 15
   
Call CrateGrid(GrdEx1, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(GrdEx1, mCArray, , False)

GrdEx1.AllowEdit = True
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg

End Sub

Private Sub GrdEx1_Change()
   Dim i As Long
   
   For i = 1 To GrdEx1.ItemCount
      If i = GrdEx1.RowIndex(GrdEx1.row) Then
         If val(GrdEx1.value(1)) <> 0 Then
            Debug.Print ("check")
         Else
            Debug.Print ("uncheck")
         End If
      End If
   Next
   
End Sub

Private Sub GrdEX1_DblClick()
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
   Call gErrhandler.LogError(MODULE_NAME, "GrdEx1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GrdEx1_KeyDown(KeyCode As Integer, Shift As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "GrdEx1_KeyDown")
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

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   GrdEx1.ItemCount = Item
   GrdEx1.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
Dim OldmskDate As String
Dim obj As control
      
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      For Each obj In Me
         If TypeOf obj Is SmartTextBox Then
            obj.Text = ""
         End If
      Next
      Call GridRebind(0)
      cmdChoose.Enabled = False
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

Private Sub txtDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(txtDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDoc_no_Change()
On Error GoTo ErrHandle
   If lost_focus_doc_no <> "" Then
      lost_focus_doc_no = ""
      Call ClearField
      mLock.UnlockUI
      txtDoc_no.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtDoc_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDoc_no_GotFocus", gErrhandler.LastErrMsg
End Sub



