VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS193 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   5325
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7620
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   7620
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   4830
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6165
      TabIndex        =   2
      Top             =   4830
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4665
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   7410
      _ExtentX        =   13070
      _ExtentY        =   8229
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      UseEvenOddColor =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS193.frx":0000
      FormatStyle(2)  =   "frmEMSS193.frx":00E0
      FormatStyle(3)  =   "frmEMSS193.frx":023C
      FormatStyle(4)  =   "frmEMSS193.frx":02EC
      FormatStyle(5)  =   "frmEMSS193.frx":03A0
      FormatStyle(6)  =   "frmEMSS193.frx":0478
      FormatStyle(7)  =   "frmEMSS193.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS193.frx":0550
   End
End
Attribute VB_Name = "frmEMSS193"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS193"
Private Const SCREEN_ID = "EMSS193"
Private Const TITLE_NAME = "เลือกหมายเลขเครื่องจักรกล"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private DOHID As String
Private DOHNO As String
Private License As String
Private Owner_ID As String
Private Owner_Code As String
Private Owner_Name As String
Private Rent_ID As String
Private Rent_Code As String
Private Rent_name As String
Private EQ_Code As String
Private EQ_Name As String
Private Old_Status As String
Private Old_Exp_Date As String
Private Old_Reason_Code As String
Private PrvID As String
Private PrvName As String
Private mCancel As Boolean
Private NO As String
Private num As String

Private Const CONST_COL_COUNT = 17

Private Enum COL
   Order_NO = 0
   DOH_NO
   License_Num
   PRV_NAME
   
   'Hide
   
   DOH_ID
   OWNER_ORG_ID
   OWNER_ORG_NAME
   OWNER_ORG_CODE
   RENT_ORG_ID
   RENT_ORG_CODE
   RENT_ORG_NAME
   EQ_STATUS
   EQ_STATUS_NAME
   Old_Reg_Status
   Old_Reg_Exp_Date
   Old_Reg_Reason_Code
   License_Prv_ID
End Enum


Public Property Get CANCEL() As Boolean
   CANCEL = mCancel
End Property
Public Property Get getDOH_ID() As String
   getDOH_ID = DOHID
End Property

Public Property Get getDOH_NO() As String
   getDOH_NO = DOHNO
End Property

Public Property Get getLICENSE_NUM() As String
   getLICENSE_NUM = License
End Property

Public Property Get getOWNER_ORG_ID() As String
   getOWNER_ORG_ID = Owner_ID
End Property

Public Property Get getOWNER_ORG_CODE() As String
   getOWNER_ORG_CODE = Owner_Code
End Property

Public Property Get getOWNER_ORG_NAME() As String
   getOWNER_ORG_NAME = Owner_Name
End Property

Public Property Get getRENT_ORG_ID() As String
   getRENT_ORG_ID = Rent_ID
End Property

Public Property Get getRENT_ORG_CODE() As String
   getRENT_ORG_CODE = Rent_Code
End Property

Public Property Get getRENT_ORG_NAME() As String
   getRENT_ORG_NAME = Rent_name
End Property

Public Property Get getEQ_STATUS() As String
   getEQ_STATUS = EQ_Code
End Property

Public Property Get getEQ_STATUS_NAME() As String
   getEQ_STATUS_NAME = EQ_Name
End Property

Public Property Get getOLD_REG_STATUS() As String
   getOLD_REG_STATUS = Old_Status
End Property

Public Property Get getOLD_REG_EXP_DATE() As String
   getOLD_REG_EXP_DATE = Old_Exp_Date
End Property

Public Property Get getOLD_REG_REASON_CODE() As String
   getOLD_REG_REASON_CODE = Old_Reason_Code
End Property

Public Property Get getLICENSE_PRV_ID() As String
   getLICENSE_PRV_ID = PrvID
End Property

Public Property Get getPRV_NAME() As String
   getPRV_NAME = PrvName
End Property

Public Property Let setDOH_NO(pData As String)
   NO = pData
End Property

Public Property Let setLICENSE_NUM(pData As String)
   num = pData
End Property

'==================================== SUB PROGRAM ==============================

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim pData(CONST_COL_COUNT) As String
   Dim NO As String
   Dim License As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_DOH_ID As String
   Dim out_DOH_NO As String
   Dim out_LICENSE_NUM As String
   Dim out_OWNER_ORG_ID As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_OWNER_ORG_CODE As String
   Dim out_RENT_ORG_ID As String
   Dim out_RENT_ORG_CODE As String
   Dim out_RENT_ORG_NAME As String
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   Dim out_OLD_REG_STATUS As String
   Dim out_OLD_REG_EXP_DATE As String
   Dim out_OLD_REG_REASON_CODE As String
   Dim out_LICENSE_PRV_ID As String
   Dim out_PRV_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_DOH_ID As Long
   Dim lng_DOH_NO As Long
   Dim lng_LICENSE_NUM As Long
   Dim lng_OWNER_ORG_ID As Long
   Dim lng_OWNER_ORG_NAME As Long
   Dim lng_OWNER_ORG_CODE As Long
   Dim lng_RENT_ORG_ID As Long
   Dim lng_RENT_ORG_CODE As Long
   Dim lng_RENT_ORG_NAME As Long
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim lng_OLD_REG_STATUS As Long
   Dim lng_OLD_REG_EXP_DATE As Long
   Dim lng_OLD_REG_REASON_CODE As Long
   Dim lng_LICENSE_PRV_ID As Long
   Dim lng_PRV_NAME As Long
   Dim blnEOF As Boolean
   
   Dim RowCount As Long
   Dim i As Long

   LoadData = False
   
   Call mCArray.init(CONST_COL_COUNT)
   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_NUM", num) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_GetEqStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   out_OWNER_ORG_ID = SASDGetValue(gSaSc, rcode, "OWNER_ORG_ID")
   out_OWNER_ORG_NAME = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   out_OWNER_ORG_CODE = SASDGetValue(gSaSc, rcode, "OWNER_ORG_CODE")
   out_RENT_ORG_ID = SASDGetValue(gSaSc, rcode, "RENT_ORG_ID")
   out_RENT_ORG_CODE = SASDGetValue(gSaSc, rcode, "RENT_ORG_CODE")
   out_RENT_ORG_NAME = SASDGetValue(gSaSc, rcode, "RENT_ORG_NAME")
   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   out_OLD_REG_STATUS = SASDGetValue(gSaSc, rcode, "OLD_REG_STATUS")
   out_OLD_REG_EXP_DATE = SASDGetValue(gSaSc, rcode, "OLD_REG_EXP_DATE")
   out_OLD_REG_REASON_CODE = SASDGetValue(gSaSc, rcode, "OLD_REG_REASON_CODE")
   out_LICENSE_PRV_ID = SASDGetValue(gSaSc, rcode, "LICENSE_PRV_ID")
   out_PRV_NAME = SASDGetValue(gSaSc, rcode, "PRV_NAME")
   
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_DOH_ID = 1
   lng_DOH_NO = 1
   lng_LICENSE_NUM = 1
   lng_OWNER_ORG_ID = 1
   lng_OWNER_ORG_NAME = 1
   lng_OWNER_ORG_CODE = 1
   lng_RENT_ORG_ID = 1
   lng_RENT_ORG_CODE = 1
   lng_RENT_ORG_NAME = 1
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   lng_OLD_REG_STATUS = 1
   lng_OLD_REG_EXP_DATE = 1
   lng_OLD_REG_REASON_CODE = 1
   lng_LICENSE_PRV_ID = 1
   lng_PRV_NAME = 1

    For i = 0 To RowCount - 1
      pData(COL.Order_NO) = i + 1
      pData(COL.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      pData(COL.DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
      pData(COL.License_Num) = Trim$(GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF))
      pData(COL.OWNER_ORG_ID) = Trim$(GetParam(out_OWNER_ORG_ID, lng_OWNER_ORG_ID, blnEOF))
      pData(COL.OWNER_ORG_NAME) = Trim$(GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF))
      pData(COL.OWNER_ORG_CODE) = Trim$(GetParam(out_OWNER_ORG_CODE, lng_OWNER_ORG_CODE, blnEOF))
      pData(COL.RENT_ORG_ID) = Trim$(GetParam(out_RENT_ORG_ID, lng_RENT_ORG_ID, blnEOF))
      pData(COL.RENT_ORG_CODE) = Trim$(GetParam(out_RENT_ORG_CODE, lng_RENT_ORG_CODE, blnEOF))
      pData(COL.RENT_ORG_NAME) = Trim$(GetParam(out_RENT_ORG_NAME, lng_RENT_ORG_NAME, blnEOF))
      pData(COL.EQ_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      pData(COL.Old_Reg_Status) = Trim$(GetParam(out_OLD_REG_STATUS, lng_OLD_REG_STATUS, blnEOF))
      pData(COL.Old_Reg_Exp_Date) = modDate.ThaiDate(Trim$(GetParam(out_OLD_REG_EXP_DATE, lng_OLD_REG_EXP_DATE, blnEOF)))
      pData(COL.Old_Reg_Reason_Code) = Trim$(GetParam(out_OLD_REG_REASON_CODE, lng_OLD_REG_REASON_CODE, blnEOF))
      pData(COL.License_Prv_ID) = Trim$(GetParam(out_LICENSE_PRV_ID, lng_LICENSE_PRV_ID, blnEOF))
      pData(COL.PRV_NAME) = Trim$(GetParam(out_PRV_NAME, lng_PRV_NAME, blnEOF))
      
      mCArray.Add pData
   Next i
   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEquip")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขทะเบียน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จังหวัด", 3, jgexAlignCenter)

   m_TotalWidth = 10

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 450)
   Call mCArray.init(CONST_COL_COUNT)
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


Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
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
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   mCancel = True
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadData
   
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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS193 = Nothing
   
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectData
BEFORE_EXIT:

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= BUTTON ================================

Private Sub SelectData()
On Error GoTo ErrHandle
      
   If grdData.row <= 0 Then GoTo BEFORE_EXIT
   
   DOHNO = grdData.value(COL.DOH_NO + 1)
   mCancel = False
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub
Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         DOHID = mCArray(grdData.row, COL.DOH_ID)
         DOHNO = mCArray(grdData.row, COL.DOH_NO)
         License = mCArray(grdData.row, COL.License_Num)
         Owner_ID = mCArray(grdData.row, COL.OWNER_ORG_ID)
         Owner_Code = mCArray(grdData.row, COL.OWNER_ORG_CODE)
         Owner_Name = mCArray(grdData.row, COL.OWNER_ORG_NAME)
         Rent_ID = mCArray(grdData.row, COL.RENT_ORG_ID)
         Rent_Code = mCArray(grdData.row, COL.RENT_ORG_CODE)
         Rent_name = mCArray(grdData.row, COL.RENT_ORG_NAME)
         EQ_Code = mCArray(grdData.row, COL.EQ_STATUS)
         EQ_Name = mCArray(grdData.row, COL.EQ_STATUS_NAME)
         Old_Status = mCArray(grdData.row, COL.Old_Reg_Status)
         Old_Exp_Date = mCArray(grdData.row, COL.Old_Reg_Exp_Date)
         Old_Reason_Code = mCArray(grdData.row, COL.Old_Reg_Reason_Code)
         PrvID = mCArray(grdData.row, COL.License_Prv_ID)
         PrvName = mCArray(grdData.row, COL.PRV_NAME)
      End If
   End If
   
   Unload Me
   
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
