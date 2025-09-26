VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS273_3 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Form1"
   ClientHeight    =   5580
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   ScaleHeight     =   5580
   ScaleWidth      =   10560
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdInvoid 
      Caption         =   "ออกใบแจ้งหนี้"
      Height          =   375
      Left            =   7470
      TabIndex        =   3
      Top             =   5100
      Width           =   1680
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ยกเลิกส่งฝ่ายบัญชี"
      Height          =   375
      Left            =   7470
      TabIndex        =   2
      Top             =   5100
      Width           =   1680
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9195
      TabIndex        =   0
      Top             =   5100
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4965
      Left            =   135
      TabIndex        =   1
      Top             =   60
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   8758
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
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
      FormatStyle(1)  =   "frmEMSS273_3.frx":0000
      FormatStyle(2)  =   "frmEMSS273_3.frx":00E0
      FormatStyle(3)  =   "frmEMSS273_3.frx":023C
      FormatStyle(4)  =   "frmEMSS273_3.frx":02EC
      FormatStyle(5)  =   "frmEMSS273_3.frx":03A0
      FormatStyle(6)  =   "frmEMSS273_3.frx":0478
      FormatStyle(7)  =   "frmEMSS273_3.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS273_3.frx":0550
   End
End
Attribute VB_Name = "frmEMSS273_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS273_3"
Private Const SCREEN_ID = "EMSS273_3"
Private Const TITLE_NAME1 = "ยกเลิกส่งฝ่ายบัญชี"
Private Const TITLE_NAME2 = "การเงินดึงเรื่องเพื่อออกใบแจ้งหนี้"
Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long
Private mArray As CgrdArray
Private mGridEX As CGridEX
  

Private Const CONS3_COL_CHK = 0
Private Const CONS3_COL_SEQ = 1
Private Const CONS3_COL_SEND_DATE = 2
Private Const CONS3_COL_SEND_NO = 3
Private Const CONS3_COL_RENTER_NAME = 4
Private Const CONS3_COL_DOC_NO = 5
Private Const CONS3_COL_DOC_DATE = 6
Private Const CONS3_COL_INSTAL_NO = 7
Private Const CONS3_COL_ADJ_RENT_NO = 8
Private Const CONS3_COL_INSTAL_FROM_DATE = 9
Private Const CONS3_COL_INSTAL_TO_DATE = 10
Private Const CONS3_COL_NET_INSTAL_RENT_AMT = 11
Private Const CONS3_COL_OT_AMT = 12
Private Const CONS3_COL_RENT_AMT = 13
Private Const CONS3_COL_DRIVE_AMT = 14
Private Const CONS3_COL_DISCOUNT_AMT = 15
Private Const CONS3_COL_VAT_AMT = 16
Private Const CONS3_COL_FINE_AMT = 17
Private Const CONS3_COL_NET_RENT_AMT = 18
Private Const CONS3_COL_SIGN_CREATE_NAME = 19
Private Const CONS3_COL_SIGN_CREATE_DATE = 20
Private Const CONS3_COL_SIGN_VERIFY_NAME = 21
Private Const CONS3_COL_SIGN_VERIFY_DATE = 22
Private Const CONS3_COL_INSTAL_ID = 23
Private Const CONS3_COL_RENT_ID = 24
Private Const CONS3_COL_RENTER_ID = 25
Private Const CONS3_COL_SEND_RENT_ID = 26
Private Const CONS3_COL_RENTER_TYPE = 27
Private Const CONS3_COL_BUDGET_EQUIP_TYPE = 28
Private Const CONS3_COL_INSTAL_RENT_DAYS = 29
Private Const CONS3_COL_VAT_FLAG = 30
Private Const CONS3_COL_ADJ_RENT_ID = 31
Private Const CONS3_COL_SIGN_CREATE_POS = 32
Private Const CONS3_COL_SIGN_VERIFY_POS = 33
Private Const CONS3_COL_CAL_INSTAL_RENT_ID = 34
Private Const CONS3_COL_DISCOUNT_PERCENT = 35
Private Const CONS3_COL_VAT_PERCENT = 36
Private Const CONS3_COL_COUNT = 37

Private Cancel As Boolean
Private mPSASD As Long
Private TITLE_NAME As String
Private mscreenMode As String

Public Property Let SetPSASD(value As Long)
   mPSASD = value
End Property
Public Property Let Mode(val As String)
'1 = cancel
'2 = invoid
   mscreenMode = val
End Property

Public Property Get CancelClick() As Boolean
   CancelClick = Cancel
End Property
Private Sub initGrid3()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 3, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันเวลาส่งฝ่ายบัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่ส่งฝ่ายบัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แก้ไขค่าเช่าครั้งที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รอบเก็บเงิน จากวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าตามสัญญาเช่า", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าที่ทำงานเกินเวลา", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าจากการคำนวณ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าพนักงานขับ / ควบคุม", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่วนลด", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Vat (บาท)", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าปรับ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าเช่าที่เรียกเก็บ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้จัดทำ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ตรวจสอบ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสอบ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INSTAL_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SEND_RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENTER_TYPE", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_EQUIP_TYPE", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INSTAL_RENT_DAYS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT_FLAG", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ADJ_RENT_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SIGN_CREATE_POS", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SIGN_VERIFY_POS", 2, jgexAlignCenter, , , False)

   m_TotalWidth = 26

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONS3_COL_COUNT)

   Call mGridEX.InitObject(grdData, mArray, , False)


   grdData.Columns(CONS3_COL_CHK + 1).Width = 405
   grdData.Columns(CONS3_COL_SEQ + 1).Width = 675
   grdData.Columns(CONS3_COL_SEND_DATE + 1).Width = 1740
   grdData.Columns(CONS3_COL_SEND_NO + 1).Width = 1620
   grdData.Columns(CONS3_COL_RENTER_NAME + 1).Width = 2400
   grdData.Columns(CONS3_COL_DOC_NO + 1).Width = 1470
   grdData.Columns(CONS3_COL_DOC_DATE + 1).Width = 1095
   grdData.Columns(CONS3_COL_INSTAL_NO + 1).Width = 660
   grdData.Columns(CONS3_COL_INSTAL_FROM_DATE + 1).Width = 1725
   grdData.Columns(CONS3_COL_INSTAL_TO_DATE + 1).Width = 1230
   grdData.Columns(CONS3_COL_NET_INSTAL_RENT_AMT + 1).Width = 1680
   grdData.Columns(CONS3_COL_OT_AMT + 1).Width = 1750
   grdData.Columns(CONS3_COL_RENT_AMT + 1).Width = 1785
   grdData.Columns(CONS3_COL_DRIVE_AMT + 1).Width = 2040
   grdData.Columns(CONS3_COL_DISCOUNT_AMT + 1).Width = 1635
   grdData.Columns(CONS3_COL_VAT_AMT + 1).Width = 1800
   grdData.Columns(CONS3_COL_FINE_AMT + 1).Width = 1515
   grdData.Columns(CONS3_COL_NET_RENT_AMT + 1).Width = 1860
   grdData.Columns(CONS3_COL_SIGN_CREATE_NAME + 1).Width = 1575
   grdData.Columns(CONS3_COL_SIGN_CREATE_DATE + 1).Width = 1065
   grdData.Columns(CONS3_COL_SIGN_VERIFY_NAME + 1).Width = 2010
   grdData.Columns(CONS3_COL_SIGN_VERIFY_DATE + 1).Width = 1335
   grdData.Columns(CONS3_COL_ADJ_RENT_NO + 1).Width = 1455
   grdData.Columns(CONS3_COL_INSTAL_ID + 1).Width = 915



   Set fmtCon = grdData.FmtConditions.Add(CONS3_COL_ADJ_RENT_NO + 1, jgexNotEqual, "")
   fmtCon.FormatStyle.BackColor = &HC0E0FF
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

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


Private Sub cmdInvoid_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sDetail As String
   If MsgBox(GetMsg(Confirmation, "ออกใบแจ้งหนี้"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   If Not CancelSend Then GoTo BEFORE_EXIT
   Cancel = False
   Me.Hide

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInvoid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   If Not CancelSend Then GoTo BEFORE_EXIT
   Cancel = False
   Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function CancelSend() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long
Dim pMsgUpdateCalRent As String

   CancelSend = False
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   For i = 0 To mArray.ItemCount - 1
      If Not SASDAddVar_Array(gSASc, pSASD, "CAL_INSTAL_RENT_ID", mArray(i + 1, CONS3_COL_CAL_INSTAL_RENT_ID), i) Then GoTo BEFORE_EXIT
   Next i
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", i) Then GoTo BEFORE_EXIT
   
   If mscreenMode = "1" Then
      If Not CallService(gSASc, "E2_CancelSendInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT

      pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
      If pMsgUpdateCalRent <> "" Then
         Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
      End If
   Else
      If Not CallService(gSASc, "E2_AccConfirmInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   End If
   'Check data
   If Not SASDShow_Return_None(gSASc, rcode) Then GoTo BEFORE_EXIT
   
CancelSend = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelSend")
   Err.Raise gErrhandler.LastErrNo, "CancelSend", gErrhandler.LastErrMsg
End Function
Private Sub Form_Load()
 Set mLock = New clsLockUI
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   If mscreenMode = "1" Then
      TITLE_NAME = TITLE_NAME1
      cmdInvoid.Visible = False
      cmdInvoid.Enabled = False
      cmdSave.Visible = True
      cmdSave.Enabled = True
   Else
      TITLE_NAME = TITLE_NAME2
      cmdInvoid.Visible = True
      cmdInvoid.Enabled = True
      cmdSave.Visible = False
      cmdSave.Enabled = False
   End If
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mArray = New CgrdArray
   Set mGridEX = New CGridEX
   Call initGrid3
   Call LoadData
   Cancel = True
   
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
Private Sub LoadData()
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim cls As clsPipeData
Dim i As Long
   pSASD = mPSASD
   If Not CallService(gSASc, "E2_LstSendForCancel", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If gSASc.SASDGetValue(rcode, "RET_CODE") <> "0" Then GoTo BEFORE_EXIT


   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, Rowcount, CONS3_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear
   Call cls.SetValue(CONS3_COL_INSTAL_ID, "INSTAL_ID")
   Call cls.SetValue(CONS3_COL_RENT_ID, "RENT_ID")
   Call cls.SetValue(CONS3_COL_RENTER_ID, "RENTER_ID")
   Call cls.SetValue(CONS3_COL_SEND_RENT_ID, "SEND_RENT_ID")
   Call cls.SetValue(CONS3_COL_SEND_DATE, "SEND_DATE")
   Call cls.SetValue(CONS3_COL_SEND_NO, "SEND_NO")
   Call cls.SetValue(CONS3_COL_RENTER_TYPE, "RENTER_TYPE")
   Call cls.SetValue(CONS3_COL_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(CONS3_COL_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONS3_COL_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONS3_COL_BUDGET_EQUIP_TYPE, "BUDGET_EQUIP_TYPE")
   Call cls.SetValue(CONS3_COL_INSTAL_NO, "INSTAL_NO")
   Call cls.SetValue(CONS3_COL_INSTAL_RENT_DAYS, "INSTAL_RENT_DAYS")
   Call cls.SetValue(CONS3_COL_INSTAL_FROM_DATE, "INSTAL_FROM_DATE")
   Call cls.SetValue(CONS3_COL_INSTAL_TO_DATE, "INSTAL_TO_DATE")
   Call cls.SetValue(CONS3_COL_NET_INSTAL_RENT_AMT, "NET_INSTAL_RENT_AMT")
   Call cls.SetValue(CONS3_COL_OT_AMT, "OT_AMT")
   Call cls.SetValue(CONS3_COL_RENT_AMT, "RENT_AMT")
   Call cls.SetValue(CONS3_COL_DRIVE_AMT, "DRIVE_AMT")
   Call cls.SetValue(CONS3_COL_DISCOUNT_AMT, "DISCOUNT_AMT")
   Call cls.SetValue(CONS3_COL_VAT_FLAG, "VAT_FLAG")
   Call cls.SetValue(CONS3_COL_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(CONS3_COL_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(CONS3_COL_NET_RENT_AMT, "NET_RENT_AMT")
   Call cls.SetValue(CONS3_COL_ADJ_RENT_NO, "ADJ_RENT_NO")
   Call cls.SetValue(CONS3_COL_ADJ_RENT_ID, "ADJ_RENT_ID")
   Call cls.SetValue(CONS3_COL_SIGN_CREATE_NAME, "SIGN_CREATE_NAME")
   Call cls.SetValue(CONS3_COL_SIGN_CREATE_POS, "SIGN_CREATE_POS")
   Call cls.SetValue(CONS3_COL_SIGN_CREATE_DATE, "SIGN_CREATE_DATE")
   Call cls.SetValue(CONS3_COL_SIGN_VERIFY_NAME, "SIGN_VERIFY_NAME")
   Call cls.SetValue(CONS3_COL_SIGN_VERIFY_POS, "SIGN_VERIFY_POS")
   Call cls.SetValue(CONS3_COL_SIGN_VERIFY_DATE, "SIGN_VERIFY_DATE")
 
   Call cls.SetValue(CONS3_COL_CAL_INSTAL_RENT_ID, "CAL_INSTAL_RENT_ID")
   Call cls.SetValue(CONS3_COL_DISCOUNT_PERCENT, "DISCOUNT_PERCENT")
   Call cls.SetValue(CONS3_COL_VAT_PERCENT, "VAT_PERCENT")
   
   ReDim pData(0 To CONS3_COL_COUNT) As String
   
   For i = 1 To Rowcount
      pData(CONS3_COL_SEQ) = i
      pData(CONS3_COL_CHK) = ""
   
      pData(CONS3_COL_INSTAL_ID) = cls.GetValue(CONS3_COL_INSTAL_ID)
      pData(CONS3_COL_RENT_ID) = cls.GetValue(CONS3_COL_RENT_ID)
      pData(CONS3_COL_RENTER_ID) = cls.GetValue(CONS3_COL_RENTER_ID)
      pData(CONS3_COL_SEND_RENT_ID) = cls.GetValue(CONS3_COL_SEND_RENT_ID)
      pData(CONS3_COL_SEND_DATE) = ThaiDate(cls.GetValue(CONS3_COL_SEND_DATE))
      pData(CONS3_COL_SEND_NO) = cls.GetValue(CONS3_COL_SEND_NO)
      pData(CONS3_COL_RENTER_TYPE) = cls.GetValue(CONS3_COL_RENTER_TYPE)
      pData(CONS3_COL_RENTER_NAME) = cls.GetValue(CONS3_COL_RENTER_NAME)
      pData(CONS3_COL_DOC_NO) = cls.GetValue(CONS3_COL_DOC_NO)
      pData(CONS3_COL_DOC_DATE) = ThaiDate(cls.GetValue(CONS3_COL_DOC_DATE))
      pData(CONS3_COL_BUDGET_EQUIP_TYPE) = cls.GetValue(CONS3_COL_BUDGET_EQUIP_TYPE)
      pData(CONS3_COL_INSTAL_NO) = cls.GetValue(CONS3_COL_INSTAL_NO)
      pData(CONS3_COL_INSTAL_RENT_DAYS) = cls.GetValue(CONS3_COL_INSTAL_RENT_DAYS)
      pData(CONS3_COL_INSTAL_FROM_DATE) = ThaiDate(cls.GetValue(CONS3_COL_INSTAL_FROM_DATE))
      pData(CONS3_COL_INSTAL_TO_DATE) = ThaiDate(cls.GetValue(CONS3_COL_INSTAL_TO_DATE))
      pData(CONS3_COL_NET_INSTAL_RENT_AMT) = Format_Number(cls.GetValue(CONS3_COL_NET_INSTAL_RENT_AMT))
      pData(CONS3_COL_OT_AMT) = Format_Number(cls.GetValue(CONS3_COL_OT_AMT))
      pData(CONS3_COL_RENT_AMT) = Format_Number(cls.GetValue(CONS3_COL_RENT_AMT))
      pData(CONS3_COL_DRIVE_AMT) = Format_Number(cls.GetValue(CONS3_COL_DRIVE_AMT))
      pData(CONS3_COL_DISCOUNT_AMT) = Format_Number(cls.GetValue(CONS3_COL_DISCOUNT_AMT))
      pData(CONS3_COL_VAT_FLAG) = cls.GetValue(CONS3_COL_VAT_FLAG)
      If pData(CONS3_COL_VAT_FLAG) = "Y" Then pData(CONS3_COL_VAT_AMT) = Format_Number(cls.GetValue(CONS3_COL_VAT_AMT))
      pData(CONS3_COL_FINE_AMT) = Format_Number(cls.GetValue(CONS3_COL_FINE_AMT))
      pData(CONS3_COL_NET_RENT_AMT) = Format_Number(cls.GetValue(CONS3_COL_NET_RENT_AMT))
      pData(CONS3_COL_ADJ_RENT_NO) = cls.GetValue(CONS3_COL_ADJ_RENT_NO)
      'If pData(CONS3_COL_ADJ_RENT_NO) <> "" Then pData(CONS3_COL_ADJ_RENT_NO) = Format_Number(pData(CONS3_COL_ADJ_RENT_NO), 0, False)
      pData(CONS3_COL_ADJ_RENT_ID) = cls.GetValue(CONS3_COL_ADJ_RENT_ID)
      pData(CONS3_COL_SIGN_CREATE_NAME) = cls.GetValue(CONS3_COL_SIGN_CREATE_NAME)
      pData(CONS3_COL_SIGN_CREATE_POS) = cls.GetValue(CONS3_COL_SIGN_CREATE_POS)
      pData(CONS3_COL_SIGN_CREATE_DATE) = ThaiDate(cls.GetValue(CONS3_COL_SIGN_CREATE_DATE))
      pData(CONS3_COL_SIGN_VERIFY_NAME) = cls.GetValue(CONS3_COL_SIGN_VERIFY_NAME)
      pData(CONS3_COL_SIGN_VERIFY_POS) = cls.GetValue(CONS3_COL_SIGN_VERIFY_POS)
      pData(CONS3_COL_SIGN_VERIFY_DATE) = ThaiDate(cls.GetValue(CONS3_COL_SIGN_VERIFY_DATE))
      pData(CONS3_COL_CAL_INSTAL_RENT_ID) = cls.GetValue(CONS3_COL_CAL_INSTAL_RENT_ID)
      pData(CONS3_COL_DISCOUNT_PERCENT) = cls.GetValue(CONS3_COL_DISCOUNT_PERCENT)
      pData(CONS3_COL_VAT_PERCENT) = cls.GetValue(CONS3_COL_VAT_PERCENT)
      
      If pData(CONS3_COL_VAT_FLAG) = "N" Then pData(CONS3_COL_VAT_AMT) = "-"
      mArray.Add pData
   Next i
   mGridEX.Rebind
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSendInstal")
   Err.Raise gErrhandler.LastErrNo, "LoadDataSendInstal", gErrhandler.LastErrMsg
End Sub
