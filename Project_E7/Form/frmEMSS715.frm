VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS715 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-26"
   ClientHeight    =   5715
   ClientLeft      =   465
   ClientTop       =   1560
   ClientWidth     =   8670
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5715
   ScaleWidth      =   8670
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   1395
      Left            =   60
      TabIndex        =   7
      Top             =   60
      Width           =   8535
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   2460
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   990
         Width           =   2500
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5895
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3615
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   7020
         TabIndex        =   4
         Top             =   630
         Width           =   1230
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   7020
         TabIndex        =   3
         Top             =   210
         Width           =   1230
      End
      Begin EMS.SmartTextBox txtTranNo 
         Height          =   315
         Left            =   2460
         TabIndex        =   0
         Top             =   270
         Width           =   2500
         _ExtentX        =   4419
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
         Index           =   0
         Left            =   2460
         TabIndex        =   1
         Top             =   630
         Width           =   1110
         _ExtentX        =   1958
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
         Left            =   4740
         TabIndex        =   2
         Top             =   630
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         Height          =   195
         Left            =   1890
         TabIndex        =   14
         Top             =   1050
         Width           =   465
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4440
         TabIndex        =   13
         Top             =   690
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบโอนย้ายเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1260
         TabIndex        =   9
         Top             =   330
         Width           =   1125
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1680
         TabIndex        =   8
         Top             =   690
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   5265
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7380
      TabIndex        =   6
      Top             =   5265
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3740
      Left            =   60
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1500
      Width           =   8550
      _ExtentX        =   15081
      _ExtentY        =   6588
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS715.frx":0000
      Column(2)       =   "frmEMSS715.frx":0130
      Column(3)       =   "frmEMSS715.frx":0284
      Column(4)       =   "frmEMSS715.frx":039C
      Column(5)       =   "frmEMSS715.frx":04B0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS715.frx":05E0
      FormatStyle(2)  =   "frmEMSS715.frx":073C
      FormatStyle(3)  =   "frmEMSS715.frx":07EC
      FormatStyle(4)  =   "frmEMSS715.frx":08A0
      FormatStyle(5)  =   "frmEMSS715.frx":0978
      FormatStyle(6)  =   "frmEMSS715.frx":0A30
      ImageCount      =   0
      PrinterProperties=   "frmEMSS715.frx":0B10
   End
End
Attribute VB_Name = "frmEMSS715"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS715"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-26"
Private Const SCREEN_ID = "EMSS715"
Private mAgrd As CGrdArray
Private mGrdData As CGridEX
Private mServiceName As String
Private mCancel As Boolean
   
Private Const CS_TRANS_ID = 0
Private Const CS_ORG_ID = 1
Private Const CS_DOC_NO = 2
Private Const CS_DOC_DATE = 3
Private Const CS_FROM_ORG_ID = 4
Private Const CS_FROM_ORG_CODE = 5
Private Const CS_FROM_ORG_NAME = 6
Private Const CS_TO_ORG_ID = 7
Private Const CS_TO_ORG_CODE = 8
Private Const CS_TO_ORG_NAME = 9
Private Const CS_TRANS_TYPE = 10
Private Const CS_FLAG_REC = 11

Private Const C_Column = 12
Private Const C_DOC_NO = 0
Private Const C_DOC_DATE = 1
Private Const C_FROM_ORG_NAME = 2
Private Const C_TO_ORG_NAME = 3
Private Const C_TRANS_TYPE = 4
Private Const C_FLAG_REC = 5
Private Const C_TRANS_ID = 6
Private Const C_ORG_ID = 7
Private Const C_FROM_ORG_ID = 8
Private Const C_FROM_ORG_CODE = 9
Private Const C_TO_ORG_ID = 10
Private Const C_TO_ORG_CODE = 11


Private Const CONST_FLAG_REC_OPEN = "O"   'จัดทำเอกสาร
Private Const CONST_FLAG_REC_NO = "N"         'ยังไม่ตรวจรับ (ยืนยันการโอน) , ตัดอะไหล่จากคลังพัสดุแล้ว
Private Const CONST_FLAG_REC_YES = "Y"       'ตรวจรับแล้ว


Private mTranType As String
Private mServiceOption As String
Private mFlagRec As String
Private mE8_DOC_NO As String
Private mSelected As Boolean
Private mFlagRecNotO As Boolean


Private lost_focus_txtdoc_no As String
Private lost_focus_mskDateFrom As String
Private lost_focus_mskDateTo As String
Private lost_focus_Opt As String

Public Property Let FlagRecNotO(value As Boolean)
   mFlagRecNotO = value
End Property

Public Property Let serviceOption(pValue As String)
   mServiceOption = pValue
End Property

Public Property Let lE8_DOC_NO(pValue As String)
   mE8_DOC_NO = pValue
End Property

Public Property Get TranType() As String
   TranType = mTranType
End Property

Public Property Get FlagRec() As String
   FlagRec = mFlagRec
End Property

Public Property Let TranType(pValue As String)
   mTranType = pValue
End Property

Public Property Get TranNo() As String
   TranNo = mAgrd.Data(grdData.row, C_DOC_NO)
End Property

Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property

Public Property Get Selected() As Boolean
   Selected = mSelected
End Property



Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   Call ClearField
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MyChooseClick Then
      mCancel = False
      mSelected = True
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

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   
   With grdData
      mTranType = ChangeTextToData(mAgrd(.row, C_TRANS_TYPE))
      mFlagRec = mAgrd(.row, C_FLAG_REC)
   End With
   
   If mFlagRecNotO Then
      If mFlagRec = "จัดทำเอกสาร" Then
         MsgBox "ไม่สามารถดำเนินการได้ เนื่องจากเอกสารมีสถานะจัดทำเอกสาร", vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   mCancel = True
   mSelected = False
   Me.Hide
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
   
   Call ClickCalendar(mskDate(index))

End Sub

Private Function E7_LstF126(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim sStatus As String
Dim pData() As String
Dim pData2(C_Column - 1) As String
Dim i As Long
Dim blnCondition As Boolean
Dim blnFlagOverLimitRows As Boolean
Dim sTemp As String

   E7_LstF126 = False
   mAgrd.Clear
   sCode = Trim$(txtTranNo.Text)
      
   If Trim$(mskDate(0).Text) <> gConstMskDate Then
      sS_date = DateDMY2YMD(Trim$(mskDate(0).Text))
   End If
   
   If Trim$(mskDate(1).Text) = gConstMskDate Then
      If Trim$(mskDate(0).Text <> gConstMskDate) Then
         sE_date = DateDMY2YMD(Trim$(mskDate(0).Text))
      Else
         sE_date = ""
      End If
   Else
      sE_date = DateDMY2YMD(Trim$(mskDate(1).Text))
   End If
   sStatus = EncodeDocStatus(cboStatus.listindex)
   
   blnCondition = False
   pSASD = gSASc.SASDAlloc

   If Not sCode = "" Then
      Call ReplaceStarWithPercent(sCode, sHaveLike)
      If Not SASDAddVar(gSASc, pSASD, "F126_NO", sCode) Then GoTo BEFORE_EXIT
   Else
      sHaveLike = "N"
   End If
   If Not SASDAddVar(gSASc, pSASD, "F126_NO_LIKE", sHaveLike) Then GoTo BEFORE_EXIT

   If Not sS_date = "" Then
      If Not SASDAddVar(gSASc, pSASD, "S_DOC_DATE", sS_date) Then GoTo BEFORE_EXIT
   End If
   If Not sE_date = "" Then
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", sE_date) Then GoTo BEFORE_EXIT
   End If
   If Not sStatus = "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If
   
   If Not (sCode = "" And sS_date = "" And sE_date = "" And sStatus = "") Then
      blnCondition = True
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TRANS_TYPE", mTranType) Then GoTo BEFORE_EXIT
   
   
   If Not blnCondition Then
       Call MsgBox(GetMsg(Require_Condition), vbExclamation)
       GoTo BEFORE_EXIT
   End If
   
   mServiceName = "E7_LstF126"
   
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   For i = 0 To Rowcount - 1
      pData = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
      pData2(C_DOC_NO) = pData(CS_DOC_NO)
      pData2(C_DOC_DATE) = pData(CS_DOC_DATE)
      pData2(C_FROM_ORG_NAME) = pData(CS_FROM_ORG_NAME)
      pData2(C_TO_ORG_NAME) = pData(CS_TO_ORG_NAME)
      pData2(C_TRANS_TYPE) = ChangeDataToText(pData(CS_TRANS_TYPE))
      pData2(C_TRANS_ID) = pData(CS_TRANS_ID)
      pData2(C_ORG_ID) = pData(CS_ORG_ID)
      pData2(C_FROM_ORG_ID) = pData(CS_FROM_ORG_ID)
      pData2(C_FROM_ORG_CODE) = pData(CS_FROM_ORG_CODE)
      pData2(C_TO_ORG_ID) = pData(CS_TO_ORG_ID)
      pData2(C_TO_ORG_CODE) = pData(CS_TO_ORG_CODE)
      pData2(C_FLAG_REC) = DecodeDocStatus(pData(CS_FLAG_REC))
      Call mAgrd.Add(pData2())
   Next

   mGrdData.Rebind
   E7_LstF126 = True
   If Rowcount > 0 Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
      Call GetResMsg(0, GetMsg(No_Data_Found, "ใบโอนย้าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_LstF126")
   Err.Raise gErrhandler.LastErrNo, "E7_LstF126", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim enErrorType As Enum_ErrorType
   
   ValidateData = False

   If ((Trim$(txtTranNo.Text) = "") And (Trim$(mskDate(0).Text) = gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate)) And cboStatus.listindex <= 0 Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call ClearField
      txtTranNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtTranNo.Text) <> "" Then
      If Len(txtTranNo.Text) > 20 Then
           Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบของเลขที่ใบโอนย้าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
           mLock.UnlockUI
           'Call ClearField
           txtTranNo.SetFocus
           GoTo BEFORE_EXIT
      End If
   End If
'   If Trim$(mskDate(0).Text <> gConstMskDate) Then
'      If Not Validate_Date(mskDate(0).Text, True, , "วันที่จัดทำ", , False) Then
'         mLock.UnlockUI
'         mskDate(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
'
'
'   If Trim$(mskDate(1).Text <> gConstMskDate) Then
'
'      If Not Validate_Date(mskDate(1).Text, True, , "ถึงวันที่", , False) Then
'         mLock.UnlockUI
'         mskDate(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'
'      sCompare = DateCompare(Trim$(mskDate(0).Text), Trim$(mskDate(1).Text))
'
'      If sCompare < 0 Then
'         Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลวันที่จัดทำน้อยกว่าวันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         'Call ClearField
'         mskDate(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'
'   End If
   
   If Not EmsValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่จัดทำ (จาก)", "วันที่จัดทำ (ถึง)", , , , enErrorType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrorType)
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim pErrCode As Long
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not E7_LstF126(pErrCode) Then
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

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   Set mAgrd = New CGrdArray
   Set mGrdData = New CGridEX
   Call mAgrd.Init(C_Column)
   Call mGrdData.InitObject(grdData, mAgrd)
   Call InitGrid
   
   mGrdData.ColumnFormat(C_DOC_DATE + 1) = cfDate
   mAgrd.Clear
   mGrdData.Rebind
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   Call InitForm_Style(Me, True, True, True)
   cmdChoose.Enabled = False
   
   
   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "จัดทำเอกสาร"
   If mTranType = "D" Then
        cboStatus.AddItem "ตัดอะไหล่จากคลังพัสดุแล้ว"
   Else
        cboStatus.AddItem "ยังไม่ตรวจรับ (ยืนยันการโอน)"
        cboStatus.AddItem "ตรวจรับแล้ว"
   End If
   cboStatus.listindex = 0
   
   If Trim$(mE8_DOC_NO) <> "" Then
      cboStatus.listindex = 0
      cboStatus.Enabled = False
   End If
   
   mCancel = True
   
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   txtTranNo.Text = ""
   mskDate(0).Text = "__/__/____"
   mskDate(1).Text = "__/__/____"
   cboStatus.listindex = 0
   
   mAgrd.Clear
   mGrdData.Rebind
   
   If cmdChoose.Enabled Then
      cmdChoose.Enabled = False
   End If
   
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdData = Nothing
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If MyChooseClick Then
      mSelected = True
      mCancel = False
      Me.Hide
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

Private Function ChangeDataToText(ByVal strTemp As String) As String
On Error GoTo ErrHandle
Dim sTemp As String

   sTemp = Trim$(strTemp)
   
   If sTemp = "P" Then
      ChangeDataToText = "โอนพัสดุ"
   ElseIf sTemp = "E" Then
      ChangeDataToText = "โอนเครื่องจักร"
   ElseIf sTemp = "O" Then
      ChangeDataToText = "โอนพัสดุจากการซื้อข้ามหน่วยงาน"
   ElseIf sTemp = "D" Then
      ChangeDataToText = "จำหน่ายอะไหล่"
   Else
      ChangeDataToText = strTemp
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeDataToText")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Function ChangeTextToData(ByVal strTemp As String) As String
On Error GoTo ErrHandle
Dim sTemp As String

   sTemp = Trim$(strTemp)
   
   If sTemp = "โอนพัสดุ" Then
      ChangeTextToData = "P"
   ElseIf sTemp = "โอนเครื่องจักร" Then
      ChangeTextToData = "E"
   ElseIf sTemp = "โอนพัสดุจากการซื้อข้ามหน่วยงาน" Then
      ChangeTextToData = "O"
   Else
      ChangeTextToData = strTemp
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeTextToData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
Dim strTemp As String

   If index = 0 Then
      If lost_focus_mskDateFrom <> "" Then
         strTemp = mskDate(0).Text
         lost_focus_mskDateFrom = ""
         Call ClearField
         mskDate(0).Text = strTemp
      End If
   ElseIf index = 1 Then
      If lost_focus_mskDateTo <> "" Then
         strTemp = mskDate(1).Text
         lost_focus_mskDateTo = ""
         Call ClearField
         mskDate(1).Text = strTemp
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

Private Sub mskDATE_GotFocus(index As Integer)
On Error GoTo ErrHandle
   If mskDate(index) <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskDate(index))
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTranNo_Change()
On Error GoTo ErrHandle
   If lost_focus_txtdoc_no <> "" Then
      lost_focus_txtdoc_no = ""
      Call ClearField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTranNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบโอนย้าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จากศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชนิดการโอน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TO_ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TO_ORG_CODE", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mAgrd.Init(C_Column)
   Call mGrdData.InitObject(grdData, mAgrd, , False)

   mGrdData.AutoSortColumn = False
   mGrdData.NotColumnResize = True
   grdData.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function EncodeDocStatus(index As Integer) As String
On Error GoTo ErrHandle
        
    Select Case index
       Case 0
          EncodeDocStatus = ""
       Case 1
          EncodeDocStatus = CONST_FLAG_REC_OPEN
       Case 2
          EncodeDocStatus = CONST_FLAG_REC_NO
       Case 3
          EncodeDocStatus = CONST_FLAG_REC_YES
    End Select

   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(code As String) As String
On Error GoTo ErrHandle
   
   Select Case code
      Case "O"
         DecodeDocStatus = "จัดทำเอกสาร"
      Case "N"
         If mTranType = "D" Then
            DecodeDocStatus = "ตัดอะไหล่จากคลังพัสดุแล้ว"
         Else
            DecodeDocStatus = "ยังไม่ตรวจรับ (ยืนยันการโอน)"
         End If
      Case "Y"
         DecodeDocStatus = "ตรวจรับแล้ว"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
