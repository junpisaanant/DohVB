VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS820 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาจน. 1"
   ClientHeight    =   5340
   ClientLeft      =   3480
   ClientTop       =   3750
   ClientWidth     =   8385
   Icon            =   "frmEMSS820.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   8385
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   90
      TabIndex        =   7
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   3
         Top             =   645
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   5250
         TabIndex        =   1
         Top             =   435
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1485
         TabIndex        =   0
         Top             =   450
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   135
         TabIndex        =   9
         Top             =   495
         Width           =   1350
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บันทึกข้อความ จน.1 "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2400
         TabIndex        =   8
         Top             =   495
         Width           =   2820
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   5
      Top             =   4860
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   6
      Top             =   4860
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3465
      Left            =   90
      TabIndex        =   4
      Top             =   1335
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   6112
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
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS820.frx":000C
      Column(2)       =   "frmEMSS820.frx":017C
      Column(3)       =   "frmEMSS820.frx":02DC
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS820.frx":0434
      FormatStyle(2)  =   "frmEMSS820.frx":0590
      FormatStyle(3)  =   "frmEMSS820.frx":0640
      FormatStyle(4)  =   "frmEMSS820.frx":06F4
      FormatStyle(5)  =   "frmEMSS820.frx":07CC
      FormatStyle(6)  =   "frmEMSS820.frx":0884
      ImageCount      =   0
      PrinterProperties=   "frmEMSS820.frx":0964
   End
End
Attribute VB_Name = "frmEMSS820"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS820"
Private Const TITLE_NAME = "ค้นหาเลขที่บันทึกข้อความ จน.1"
Private Const TITLE_NAME_2 = "ค้นหาเลขที่ จน.2"
Private Const TITLE_NAME_3 = "ค้นหาเลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"
Private Const SCREEN_ID = "EMSS820"

Private mJN1_ID As Long
Private mDoc_Date As String
Private mLike_Doc_No As String
Private mDoc_No As String
Private mRDocNo1 As String
Private mServiceType As String
Private mCase As String
Private mNotIncludeOrgID As Boolean

Dim mCArray As CgrdArray
Dim mCGridEx As CGridEX

'################ JN1 #######################
Private Const CONST_COL_COUNT = 8
Private Const CONST_YEAR = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_USR_CRATE = 3
Private Const CONST_USR_DATE_CRATE = 4
Private Const CONST_USR_EDIT = 5
Private Const CONST_USR_DATE_EDIT = 6
Private Const CONST_JN1_ID = 7

'################ JN1 FROM JN2 #######################
Private Const CONST_JN1FROMJN2_COL_COUNT = 27
Private Const CONST_JN1FROMJN2_YEAR = 0
Private Const CONST_JN1FROMJN2_DOC_NO = 1
Private Const CONST_JN1FROMJN2_DOH_NO = 2
Private Const CONST_JN1FROMJN2_DOC_DATE = 3
Private Const CONST_JN1FROMJN2_USR_CRATE = 4
Private Const CONST_JN1FROMJN2_USR_DATE_CRATE = 5
Private Const CONST_JN1FROMJN2_USR_EDIT = 6
Private Const CONST_JN1FROMJN2_USR_DATE_EDIT = 7
Private Const CONST_JN1FROMJN2_JN1_ID = 8
Private Const CONST_JN1FROMJN2_JN1_D_ID = 9
Private Const CONST_JN1FROMJN2_ORG_CODE = 10
Private Const CONST_JN1FROMJN2_PURCHASE_YEAR_THAI = 11
Private Const CONST_JN1FROMJN2_IND_AMT = 12
Private Const CONST_JN1FROMJN2_IND_AMT_YEAR_CUR = 13
Private Const CONST_JN1FROMJN2_COST = 14
Private Const CONST_JN1FROMJN2_ECO_LIFE_DOH = 15
Private Const CONST_JN1FROMJN2_REAL_LIFE = 16
Private Const CONST_JN1FROMJN2_COMMITTEE_NAME1 = 17
Private Const CONST_JN1FROMJN2_COMMITTEE_NAME2 = 18
Private Const CONST_JN1FROMJN2_COMMITTEE_NAME3 = 19
Private Const CONST_JN1FROMJN2_EQUIP_VALUE = 20
Private Const CONST_JN1FROMJN2_EQ_TYPE_NAME = 21
Private Const CONST_JN1FROMJN2_EQ_MAKE_MODEL = 22
Private Const CONST_JN1FROMJN2_ENGINE_NUM = 23
Private Const CONST_JN1FROMJN2_CHASSIS_NUM = 24
Private Const CONST_JN1FROMJN2_ORG_ID = 25
Private Const CONST_JN1FROMJN2_SP_ID = 26


'################ JN2 #######################
Private Const CONST_JN2_COL_COUNT = 10
Private Const CONST_JN2_YEAR = 0
Private Const CONST_JN2_DOC_NO = 1
Private Const CONST_JN2_DOH_NO = 2
Private Const CONST_JN2_DOC_DATE = 3
Private Const CONST_JN2_USR_CRATE = 4
Private Const CONST_JN2_USR_DATE_CRATE = 5
Private Const CONST_JN2_USR_EDIT = 6
Private Const CONST_JN2_USR_DATE_EDIT = 7
Private Const CONST_JN2_JN2_ID = 8
Private Const CONST_JN2_DOH_ID = 9

Private Const CONST_IN_BUDGET = "F"
Private Const CONST_OUT_BUDGET = "B"

Private mDOH_ID As String
Private mDOH_NO As String
Private mJN2_ID As String
Private mDocNo2 As String
Private mYear As String

Private m_sUSR_CRATE As String
Private m_sUSR_DATE_CRATE As String
Private m_sUSR_EDIT As String
Private m_sUSR_DATE_EDIT As String
Private m_sJN1_D_ID As String
Private m_sORG_CODE As String
Private m_sPURCHASE_YEAR_THAI As String
Private m_sIND_AMT As String
Private m_sIND_AMT_YEAR_CUR As String
Private m_sCOST As String
Private m_sECO_LIFE_DOH As String
Private m_sREAL_LIFE As String
Private m_sCOMMITTEE_NAME1 As String
Private m_sCOMMITTEE_NAME2 As String
Private m_sCOMMITTEE_NAME3 As String
Private m_sEQUIP_VALUE As String
Private m_sEQ_TYPE_NAME As String
Private m_sEQ_MAKE_MODEL As String
Private m_sENGINE_NUM As String
Private m_sCHASSIS_NUM As String
Private m_sORG_ID As String
Private m_sSP_ID As String
Private mFlagBudget As String
Private mServiceName As String
Private mblnCmdOK As Boolean

Private mblnReport As Boolean
Private mInputOrgID_Report As String

Public Property Let gblnReport(pData As Boolean)
   mblnReport = pData
End Property

Public Property Let gInputOrgID_Report(pData As String)
   mInputOrgID_Report = pData
End Property

Public Property Let gNotIncludeOrgID(pData As Boolean)
   mNotIncludeOrgID = pData
End Property

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Let gFlagBudget(pData As String)
   mFlagBudget = pData
End Property

Public Property Let gService_Type(pData As String)
   mServiceType = pData
End Property

Public Property Get gSP_ID() As String
   gSP_ID = m_sSP_ID
End Property

Public Property Get gEQ_TYPE_NAME() As String
   gEQ_TYPE_NAME = m_sEQ_TYPE_NAME
End Property

Public Property Get gEQ_MAKE_MODEL() As String
   gEQ_MAKE_MODEL = m_sEQ_MAKE_MODEL
End Property

Public Property Get gENGINE_NUM() As String
   gENGINE_NUM = m_sENGINE_NUM
End Property

Public Property Get gCHASSIS_NUM() As String
   gCHASSIS_NUM = m_sCHASSIS_NUM
End Property

Public Property Get gORG_ID() As String
   gORG_ID = m_sORG_ID
End Property

Public Property Get gEQUIP_VALUE() As String
   gEQUIP_VALUE = m_sEQUIP_VALUE
End Property

Public Property Get gYear() As String
   gYear = mYear
End Property

Public Property Get gDOH_ID() As String
   gDOH_ID = mDOH_ID
End Property

Public Property Get gDOH_NO() As String
   gDOH_NO = mDOH_NO
End Property

Public Property Get gJN2_ID() As String
   gJN2_ID = mJN2_ID
End Property

Public Property Get gJN_ID() As Long
   gJN_ID = mJN1_ID
End Property

Public Property Get gDocNo2() As String
   gDocNo2 = mDocNo2
End Property

Public Property Get gDocNo1() As String
   gDocNo1 = mRDocNo1
End Property

Public Property Get gDocDate() As String
   gDocDate = mDoc_Date
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Public Property Get gUSR_CRATE() As String
   gUSR_CRATE = m_sUSR_CRATE
End Property

Public Property Get gUSR_DATE_CRATE() As String
   gUSR_DATE_CRATE = m_sUSR_DATE_CRATE
End Property

Public Property Get gUSR_EDIT() As String
   gUSR_EDIT = m_sUSR_EDIT
End Property

Public Property Get gUSR_DATE_EDIT() As String
   gUSR_DATE_EDIT = m_sUSR_DATE_EDIT
End Property

Public Property Get gJN1_D_ID() As String
   gJN1_D_ID = m_sJN1_D_ID
End Property

Public Property Get gORG_CODE() As String
   gORG_CODE = m_sORG_CODE
End Property

Public Property Get gPURCHASE_YEAR_THAI() As String
   gPURCHASE_YEAR_THAI = m_sPURCHASE_YEAR_THAI
End Property

Public Property Get gIND_AMT() As String
   gIND_AMT = m_sIND_AMT
End Property

Public Property Get gIND_AMT_YEAR_CUR() As String
   gIND_AMT_YEAR_CUR = m_sIND_AMT_YEAR_CUR
End Property

Public Property Get gCOST() As String
   gCOST = m_sCOST
End Property

Public Property Get gECO_LIFE_DOH() As String
   gECO_LIFE_DOH = m_sECO_LIFE_DOH
End Property

Public Property Get gREAL_LIFE() As String
   gREAL_LIFE = m_sREAL_LIFE
End Property

Public Property Get gCOMMITTEE_NAME1() As String
   gCOMMITTEE_NAME1 = m_sCOMMITTEE_NAME1
End Property

Public Property Get gCOMMITTEE_NAME2() As String
   gCOMMITTEE_NAME2 = m_sCOMMITTEE_NAME2
End Property

Public Property Get gCOMMITTEE_NAME3() As String
   gCOMMITTEE_NAME3 = m_sCOMMITTEE_NAME3
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearTextBox
mCArray.Clear
mCGridEx.DataClear
mCGridEx.Rebind
cmdOk.enabled = False
mLock.UnlockUI
txtYear.SetFocus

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
mblnCmdOK = False
Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

If Trim$(txtYear.Text) = "" And Trim$(txtDocNo.Text) = "" Then
   Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If Not Validate_Year(txtYear, False) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim(txtDocNo.Text) <> "" Then
   mDoc_No = ReplaceStarWithPercent(txtDocNo.Text, mLike_Doc_No)
Else
   mLike_Doc_No = "N"
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData_JN1(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String
LoadData_JN1 = False
mCArray.Clear
mCGridEx.DataClear
sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "LIKE_DOC_NO", mLike_Doc_No) Then GoTo BEFORE_EXIT
If Not mNotIncludeOrgID Then
   If mblnReport Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", mInputOrgID_Report) Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   End If
End If
If sYear <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
End If
If Trim$(txtDocNo.Text) <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", mDoc_No) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_SrhJN1"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData_JN1 = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
 
   pData(CONST_YEAR) = SASDGetValue_Array(gSaSc, rcode, "BUDGET_YEAR", i)
   pData(CONST_DOC_NO) = SASDGetValue_Array(gSaSc, rcode, "DOC_NO", i)
   pData(CONST_DOC_DATE) = SASDGetValue_Array(gSaSc, rcode, "DOC_DATE", i)
   pData(CONST_USR_CRATE) = SASDGetValue_Array(gSaSc, rcode, "CREATE_USER", i)
   pData(CONST_USR_DATE_CRATE) = SASDGetValue_Array(gSaSc, rcode, "CREATE_DATETIME", i)
   pData(CONST_USR_EDIT) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_USER", i)
   pData(CONST_USR_DATE_EDIT) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_DATETIME", i)
   pData(CONST_JN1_ID) = SASDGetValue_Array(gSaSc, rcode, "JN1_ID", i)
   
   pData(CONST_USR_DATE_CRATE) = ThaiDate(pData(CONST_USR_DATE_CRATE))
   pData(CONST_USR_DATE_EDIT) = ThaiDate(pData(CONST_USR_DATE_EDIT))
   
   pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE), True)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadData_JN1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_JN1")
   Err.Raise gErrhandler.LastErrNo, "LoadData_JN1", gErrhandler.LastErrMsg
End Function

Private Function LoadData_JN1_FROM_JN2(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String
LoadData_JN1_FROM_JN2 = False
mCArray.Clear
mCGridEx.DataClear
sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "LIKE_DOC_NO", mLike_Doc_No) Then GoTo BEFORE_EXIT
If sYear <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
End If
If Trim$(txtDocNo.Text) <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", mDoc_No) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_SrhJN1"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData_JN1_FROM_JN2 = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
ReDim pData(CONST_JN1FROMJN2_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
 
   pData(CONST_JN1FROMJN2_YEAR) = SASDGetValue_Array(gSaSc, rcode, "BUDGET_YEAR", i)
   pData(CONST_JN1FROMJN2_DOC_NO) = SASDGetValue_Array(gSaSc, rcode, "DOC_NO", i)
   pData(CONST_JN1FROMJN2_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i))
   pData(CONST_JN1FROMJN2_DOC_DATE) = SASDGetValue_Array(gSaSc, rcode, "DOC_DATE", i)
   pData(CONST_JN1FROMJN2_USR_CRATE) = SASDGetValue_Array(gSaSc, rcode, "CREATE_USER", i)
   pData(CONST_JN1FROMJN2_USR_DATE_CRATE) = SASDGetValue_Array(gSaSc, rcode, "CREATE_DATETIME", i)
   pData(CONST_JN1FROMJN2_USR_EDIT) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_USER", i)
   pData(CONST_JN1FROMJN2_USR_DATE_EDIT) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_DATETIME", i)
   pData(CONST_JN1FROMJN2_JN1_ID) = SASDGetValue_Array(gSaSc, rcode, "JN1_ID", i)
   pData(CONST_JN1FROMJN2_JN1_D_ID) = SASDGetValue_Array(gSaSc, rcode, "JN1_D_ID", i)
   pData(CONST_JN1FROMJN2_ORG_CODE) = SASDGetValue_Array(gSaSc, rcode, "ORG_CODE", i)
   pData(CONST_JN1FROMJN2_PURCHASE_YEAR_THAI) = SASDGetValue_Array(gSaSc, rcode, "PURCHASE_YEAR_THAI", i)
   pData(CONST_JN1FROMJN2_IND_AMT) = SASDGetValue_Array(gSaSc, rcode, "IND_AMT", i)
   pData(CONST_JN1FROMJN2_IND_AMT_YEAR_CUR) = SASDGetValue_Array(gSaSc, rcode, "IND_AMT_YEAR_CUR", i)
   pData(CONST_JN1FROMJN2_COST) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "COST", i), 2)
   pData(CONST_JN1FROMJN2_ECO_LIFE_DOH) = SASDGetValue_Array(gSaSc, rcode, "ECO_LIFE_DOH", i)
   pData(CONST_JN1FROMJN2_REAL_LIFE) = SASDGetValue_Array(gSaSc, rcode, "REAL_LIFE", i)
   pData(CONST_JN1FROMJN2_EQ_TYPE_NAME) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_NAME", i)
   pData(CONST_JN1FROMJN2_EQ_MAKE_MODEL) = SASDGetValue_Array(gSaSc, rcode, "EQ_MAKE_MODEL", i)
   pData(CONST_JN1FROMJN2_ENGINE_NUM) = SASDGetValue_Array(gSaSc, rcode, "ENGINE_NUM", i)
   pData(CONST_JN1FROMJN2_CHASSIS_NUM) = SASDGetValue_Array(gSaSc, rcode, "CHASSIS_NUM", i)
   pData(CONST_JN1FROMJN2_ORG_ID) = SASDGetValue_Array(gSaSc, rcode, "ORG_ID", i)
   pData(CONST_JN1FROMJN2_SP_ID) = SASDGetValue_Array(gSaSc, rcode, "SP_ID", i)
   
   pData(CONST_JN1FROMJN2_COMMITTEE_NAME1) = SASDGetValue_Array(gSaSc, rcode, "COMMITTEE_NAME1", i)
   pData(CONST_JN1FROMJN2_COMMITTEE_NAME2) = SASDGetValue_Array(gSaSc, rcode, "COMMITTEE_NAME2", i)
   pData(CONST_JN1FROMJN2_COMMITTEE_NAME3) = SASDGetValue_Array(gSaSc, rcode, "COMMITTEE_NAME3", i)
   pData(CONST_JN1FROMJN2_EQUIP_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "EQUIP_VALUE", i), 2)
        
   pData(CONST_JN1FROMJN2_USR_DATE_CRATE) = ThaiDate(pData(CONST_JN1FROMJN2_USR_DATE_CRATE))
   pData(CONST_JN1FROMJN2_USR_DATE_EDIT) = ThaiDate(pData(CONST_JN1FROMJN2_USR_DATE_EDIT))
   pData(CONST_JN1FROMJN2_DOC_DATE) = ThaiDate(pData(CONST_JN1FROMJN2_DOC_DATE), True)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadData_JN1_FROM_JN2 = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_JN1_TO_JN2")
   Err.Raise gErrhandler.LastErrNo, "LoadData_JN1_TO_JN2", gErrhandler.LastErrMsg
End Function

Private Function LoadData_JN2(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String
LoadData_JN2 = False
mCArray.Clear
mCGridEx.DataClear
sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

If mblnReport Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", mInputOrgID_Report) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If

If Not modUtil.SASDAddVar(gSaSc, pSASD, "LIKE_DOC_NO", mLike_Doc_No) Then GoTo BEFORE_EXIT
If sYear <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
End If
If Trim$(txtDocNo.Text) <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", mDoc_No) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_SrhJN2"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData_JN2 = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
ReDim pData(CONST_JN2_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
 
   pData(CONST_JN2_YEAR) = SASDGetValue_Array(gSaSc, rcode, "BUDGET_YEAR", i)
   pData(CONST_JN2_DOC_NO) = SASDGetValue_Array(gSaSc, rcode, "DOC_NO", i)
   pData(CONST_JN2_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i))
   pData(CONST_JN2_DOC_DATE) = SASDGetValue_Array(gSaSc, rcode, "DOC_DATE", i)
   pData(CONST_JN2_USR_CRATE) = SASDGetValue_Array(gSaSc, rcode, "CREATE_USER", i)
   pData(CONST_JN2_USR_DATE_CRATE) = SASDGetValue_Array(gSaSc, rcode, "CREATE_DATETIME", i)
   pData(CONST_JN2_USR_EDIT) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_USER", i)
   pData(CONST_JN2_USR_DATE_EDIT) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_DATETIME", i)
   pData(CONST_JN2_JN2_ID) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
   pData(CONST_JN2_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
      
   pData(CONST_JN1FROMJN2_USR_DATE_CRATE) = ThaiDate(pData(CONST_JN1FROMJN2_USR_DATE_CRATE))
   pData(CONST_JN1FROMJN2_USR_DATE_EDIT) = ThaiDate(pData(CONST_JN1FROMJN2_USR_DATE_EDIT))
   pData(CONST_JN1FROMJN2_DOC_DATE) = ThaiDate(pData(CONST_JN1FROMJN2_DOC_DATE), True)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadData_JN2 = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_JN2")
   Err.Raise gErrhandler.LastErrNo, "LoadData_JN2", gErrhandler.LastErrMsg
End Function


Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mblnCmdOK = True
      Unload Me
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function FillData() As Boolean
On Error GoTo ErrHandle

FillData = False

If mCase = gConstCaseJN1 Then
   mYear = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_YEAR)
   mJN1_ID = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1_ID)
   mDoc_Date = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOC_DATE)
   mRDocNo1 = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOC_NO)
   
ElseIf mCase = gConstCaseJN2 Then

   mJN2_ID = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN2_JN2_ID)
   mDocNo2 = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN2_DOC_NO)
   
ElseIf mCase = gConstCaseJN1_FROM_JN2 Then
   
   If Not CheckData Then GoTo BEFORE_EXIT
      
   mYear = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_YEAR)
   mRDocNo1 = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_DOC_NO)
   mDOH_NO = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_DOH_NO)
   mDoc_Date = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_DOC_DATE)
   m_sUSR_CRATE = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_USR_CRATE)
   m_sUSR_DATE_CRATE = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_USR_DATE_CRATE)
   
   m_sUSR_EDIT = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_USR_EDIT)
   m_sUSR_DATE_EDIT = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_USR_DATE_EDIT)
   mJN1_ID = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_JN1_ID)
   m_sJN1_D_ID = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_JN1_D_ID)
   m_sORG_CODE = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_ORG_CODE)
   m_sPURCHASE_YEAR_THAI = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_PURCHASE_YEAR_THAI)
   m_sIND_AMT = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_IND_AMT)
   m_sIND_AMT_YEAR_CUR = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_IND_AMT_YEAR_CUR)
   m_sCOST = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_COST)
   m_sECO_LIFE_DOH = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_ECO_LIFE_DOH)
   m_sREAL_LIFE = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_REAL_LIFE)
   m_sCOMMITTEE_NAME1 = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_COMMITTEE_NAME1)
   m_sCOMMITTEE_NAME2 = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_COMMITTEE_NAME2)
   m_sCOMMITTEE_NAME3 = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_COMMITTEE_NAME3)
   m_sEQUIP_VALUE = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_EQUIP_VALUE)
   m_sEQ_TYPE_NAME = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_EQ_TYPE_NAME)
   m_sEQ_MAKE_MODEL = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_EQ_MAKE_MODEL)
   m_sENGINE_NUM = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_ENGINE_NUM)
   m_sCHASSIS_NUM = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_CHASSIS_NUM)
   m_sORG_ID = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_ORG_ID)
   m_sSP_ID = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_SP_ID)

End If

FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

Private Function CheckData() As Boolean
On Error GoTo ErrHandle

CheckData = False

If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_COMMITTEE_NAME1)) = "" Then
   Call GetResMsg(0, "เครื่องจักรกลที่เลือก  อยู่ในจน.1 ที่ยังไม่ได้" & vbNewLine & "บันทึกข้อมูลคณะกรรมการสอบหาข้อเท็จจริง", , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_IND_AMT)) = "" Then
   Call GetResMsg(0, "ไม่พบดัชนีผู้บริโภคปีที่ซื้อเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN1FROMJN2_IND_AMT_YEAR_CUR)) = "" Then
   Call GetResMsg(0, "ไม่พบดัชนีผู้บริโภคปีที่รายงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
   
CheckData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckData")
   Err.Raise gErrhandler.LastErrNo, "CheckData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long
If Not ValidateData Then GoTo BEFORE_EXIT
If mCase = gConstCaseJN1 Then
   If Not LoadData_JN1(Errcode) Then Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
ElseIf mCase = gConstCaseJN1_FROM_JN2 Then
   If Not LoadData_JN1_FROM_JN2(Errcode) Then Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
ElseIf mCase = gConstCaseJN2 Then
   If Not LoadData_JN2(Errcode) Then Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
End If
If grdEX.enabled Then
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      grdEX.SetFocus
      grdEX.Row = 1
      cmdOk.enabled = True
   Else
      cmdOk.enabled = False
      If Trim$(txtYear.Text) <> "" Then
         txtYear.SetFocus
      ElseIf Trim$(txtDocNo.Text) <> "" Then
         txtDocNo.SetFocus
      End If
   End If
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If StrComp(gCurrBudgetEquipType, CONST_OUT_BUDGET) = 0 Then
      Me.Caption = TITLE_NAME_3 & Space(1) & "[" & SCREEN_ID & "]"
   Else
      If mCase = gConstCaseJN2 Then
         Me.Caption = TITLE_NAME_2 & Space(1) & "[" & SCREEN_ID & "]"
         
      Else
         Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
      End If
   End If
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call InitForm_Style(Me, True, True, True)
Call SET_UI
If mCase = gConstCaseJN1 Then
   Call InitGridJN1
ElseIf mCase = gConstCaseJN1_FROM_JN2 Then
   Call InitGridJN1_FROM_JN2
ElseIf mCase = gConstCaseJN2 Then
   Call InitGridJN2
End If

Call ClearTextBox
cmdOk.enabled = False
mblnCmdOK = False
   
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

Private Sub SET_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)
If mCase = gConstCaseJN2 Then
   Label2.Caption = "เลขที่ จน.2"
Else
   Label2.Caption = "เลขที่บันทึกข้อความ จน.1"
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridJN2()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)

If gCurrBudgetEquipType = gConst_IN_BUDGET Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ตรวจสภาพเครื่องจักรกลเพื่อจำหน่าย", 6, jgexAlignLeft)
   Label2.Caption = "เลขที่ตรวจสภาพเครื่องจักรกลเพื่อจำหน่าย"
Else
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ จน.2", 4, jgexAlignLeft)
   Label2.Caption = "เลขที่ จน.2"
End If
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignLeft, , , False)

m_TotalWidth = 18
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_JN2_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridJN2")
   Err.Raise gErrhandler.LastErrNo, "InitGridJN2", gErrhandler.LastErrMsg
End Sub



Private Sub InitGridJN1()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)

If StrComp(gCurrBudgetEquipType, CONST_IN_BUDGET) = 0 Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บันทึกข้อความ จน.1", 4, jgexAlignLeft)
   Label2.Caption = "เลขที่บันทึกข้อความ จน.1 "
Else
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย", 6, jgexAlignLeft)
   Label2.Caption = "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"
End If
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN1_ID", 0, jgexAlignLeft, , , False)

m_TotalWidth = 17
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridJN1")
   Err.Raise gErrhandler.LastErrNo, "InitGridJN1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridJN1_FROM_JN2()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
If StrComp(gCurrBudgetEquipType, CONST_IN_BUDGET) = 0 Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บันทึกข้อความ จน.1", 4, jgexAlignLeft)
   Label2.Caption = "เลขที่บันทึกข้อความ จน.1 "
Else
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย", 6, jgexAlignLeft)
   Label2.Caption = "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"
End If
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN1_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN1_D_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CODE", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PURCHASE_YEAR_THAI", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "IND_AMT", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "IND_AMT_YEAR_CUR", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "COST", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ECO_LIFE_DOH", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REAL_LIFE", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "COMMITTEE_NAME1", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "COMMITTEE_NAME2", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "COMMITTEE_NAME3", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQUIP_VALUE", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_TYPE_NAME", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_MAKE_MODEL", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ENGINE_NUM", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CHASSIS_NUM", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SP_ID", 0, jgexAlignLeft, , , False)

m_TotalWidth = 18
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_JN1FROMJN2_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridJN1_FROM_JN2")
   Err.Raise gErrhandler.LastErrNo, "InitGridJN1_FROM_JN2", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Controls
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
mLock.UnlockUI
Call cmdOK_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   KeyCode = 0
   mLock.UnlockUI
   Call cmdOK_Click
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear_GotFocus", gErrhandler.LastErrMsg
End Sub
