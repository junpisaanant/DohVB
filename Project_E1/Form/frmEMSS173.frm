VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS173 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6735
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   8085
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6735
   ScaleWidth      =   8085
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   795
      Left            =   60
      TabIndex        =   4
      Top             =   90
      Width           =   7965
      Begin VB.CommandButton cmdInsurPurchase 
         Caption         =   "..."
         Height          =   325
         Left            =   3810
         TabIndex        =   7
         Top             =   330
         Width           =   435
      End
      Begin EMS.SmartTextBox txtInsurPurchase 
         Height          =   315
         Left            =   1320
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   330
         Width           =   2475
         _ExtentX        =   4366
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxLength       =   40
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
      Begin VB.Label lblDoc_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบสั่งซื้อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   330
         TabIndex        =   5
         Top             =   330
         Width           =   915
      End
   End
   Begin VB.CheckBox chkAll 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ทั้งหมด"
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Top             =   930
      Width           =   1245
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   6270
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6660
      TabIndex        =   2
      Top             =   6270
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4935
      Left            =   90
      TabIndex        =   0
      Top             =   1260
      Width           =   7890
      _ExtentX        =   13917
      _ExtentY        =   8705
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
      FormatStyle(1)  =   "frmEMSS173.frx":0000
      FormatStyle(2)  =   "frmEMSS173.frx":00E0
      FormatStyle(3)  =   "frmEMSS173.frx":023C
      FormatStyle(4)  =   "frmEMSS173.frx":02EC
      FormatStyle(5)  =   "frmEMSS173.frx":03A0
      FormatStyle(6)  =   "frmEMSS173.frx":0478
      FormatStyle(7)  =   "frmEMSS173.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS173.frx":0550
   End
End
Attribute VB_Name = "frmEMSS173"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS173"
Private Const SCREEN_ID = "EMSS173"
Private Const TITLE_NAME = "เลือกกรมธรรม์"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private IDList As CgrdArray
Private mCancel As Boolean
Private No As String
Private tmpData As CgrdArray
Private mInsurPurchaseID As String

Private Const CONST_COL_COUNT = 10

Private Enum COL
   check = 0
   ORDER_NO
   Insur_NO
   DohNo
   License_Num
   
   'Hide
   
   Insur_Type
   doc_no
   DOC_DATE
   INSUR_PURC_ID
   Insur_EQ_ID
End Enum

Public Property Get getInsur_NO(Index As Long) As String
   getInsur_NO = tmpData(Index, COL.Insur_NO)
End Property

Public Property Get getDohNo(Index As Long) As String
   getDohNo = tmpData(Index, COL.DohNo)
End Property

Public Property Get getLICENSE_NUM(Index As Long) As String
   getLICENSE_NUM = tmpData(Index, COL.License_Num)
End Property

Public Property Get getInsur_Type(Index As Long) As String
   getInsur_Type = tmpData(Index, COL.Insur_Type)
End Property

Public Property Get getInsur_EQ_ID(Index As Long) As String
   getInsur_EQ_ID = tmpData(Index, COL.Insur_EQ_ID)
End Property

Public Property Get data() As CgrdArray
      Set data = mCArray
End Property

Public Property Set Insur_EQ_ID_List(pID As CgrdArray)
   Set IDList = pID
End Property

Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property

'==================================== SUB PROGRAM ==============================

Public Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim bChkAll As Boolean
Dim iCheckCount As Integer

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim doc_no As String

   Dim DetailData(CONST_COL_COUNT) As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_Insur_EQ_ID As String
   Dim out_Insur_NO As String
   Dim out_Insur_Type As String
   Dim out_DOH_NO As String
   Dim out_LICENSE_NUM As String
   Dim out_Insur_Purc_ID As String
   Dim out_DOC_NO As String
   Dim out_DOC_DATE As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Insur_EQ_ID As Long
   Dim lng_Insur_NO As Long
   Dim lng_Insur_Type As Long
   Dim lng_DOH_NO As Long
   Dim lng_LICENSE_NUM As Long
   Dim lng_Insur_Purc_ID As Long
   Dim lng_DOC_NO As Long
   Dim lng_DOC_DATE As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", No) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   If Not modUtil.CallService(gSaSc, "E1_LstInsurEqForSend", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_Insur_EQ_ID = SASDGetValue(gSaSc, rcode, "INSUR_EQ_ID")
   out_Insur_NO = SASDGetValue(gSaSc, rcode, "INSUR_NO")
   out_Insur_Type = SASDGetValue(gSaSc, rcode, "INSUR_TYPE")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   out_Insur_Purc_ID = SASDGetValue(gSaSc, rcode, "INSUR_PURC_ID")
   out_DOC_NO = SASDGetValue(gSaSc, rcode, "DOC_NO")
   out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_Insur_EQ_ID = 1
   lng_Insur_NO = 1
   lng_Insur_Type = 1
   lng_DOH_NO = 1
   lng_LICENSE_NUM = 1
   lng_Insur_Purc_ID = 1
   lng_DOC_NO = 1
   lng_DOC_DATE = 1

   For i = 0 To RowCount - 1
      DetailData(COL.check) = "0"
      DetailData(COL.ORDER_NO) = i + 1
      DetailData(COL.Insur_NO) = Trim$(GetParam(out_Insur_NO, lng_Insur_NO, blnEOF))
      DetailData(COL.DohNo) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
      DetailData(COL.License_Num) = Trim$(GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF))
      DetailData(COL.Insur_Type) = Trim$(GetParam(out_Insur_Type, lng_Insur_Type, blnEOF))
      DetailData(COL.doc_no) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      DetailData(COL.DOC_DATE) = modDate.ThaiDate(Trim$(GetParam(out_DOC_DATE, lng_DOC_DATE, blnEOF)))
      DetailData(COL.INSUR_PURC_ID) = Trim$(GetParam(out_Insur_Purc_ID, lng_Insur_Purc_ID, blnEOF))
      DetailData(COL.Insur_EQ_ID) = Trim$(GetParam(out_Insur_EQ_ID, lng_Insur_EQ_ID, blnEOF))
      
      mCArray.Add DetailData
   Next i
   
   For j = 1 To RowCount
      For k = 1 To IDList.ItemCount
         If mCArray(j, COL.Insur_NO) = IDList(k, 1) Then
'            mCArray(j, COL.check) = "-1"
            mCArray.Remove (j)
'            iCheckCount = iCheckCount + 1
            GoTo NEXT_LOOP
         End If
      Next k
NEXT_LOOP:
   Next j
   
   chkAll.value = IIf(iCheckCount = mCArray.ItemCount, 1, 0)
   
   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT GRID ======================================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กรมธรรม์เลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 1, jgexAlignLeft)

   m_TotalWidth = 7

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 450)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
  
   grdData.Columns(COL.check + 1).Width = 495
   grdData.Columns(COL.ORDER_NO + 1).Width = 735
   grdData.Columns(COL.Insur_NO + 1).Width = 2940
   grdData.Columns(COL.DohNo + 1).Width = 1905

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub chkAll_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim i As Integer

   If chkAll.value Then
      For i = 1 To mCArray.ItemCount
         mCArray(i, COL.check) = "1"
      Next i
   Else
      For i = 1 To mCArray.ItemCount
         mCArray(i, COL.check) = "0"
      Next i
   End If
   
   mCGridEx.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub


Private Sub cmdInsurPurchase_Click()
   On Error GoTo ErrHandle
      If Not mLock.LockUI Then
         Exit Sub
      End If
      Dim frm As frmEMSS170
      Set frm = New frmEMSS170
   
      frm.Status_Y_N = "Y"
      Load frm
      frm.Show vbModal
      If frm.Cancel Then GoTo BEFORE_EXIT
      txtInsurPurchase.Text = frm.DocNO
      mInsurPurchaseID = frm.InsurPurchaseID
      No = txtInsurPurchase.Text
      Call LoadData
   
BEFORE_EXIT:
      If Not mLock Is Nothing Then mLock.UnlockUI
      Exit Sub
ErrHandle:
      If Not mLock Is Nothing Then mLock.UnlockUI
      Call gErrhandler.LogError(MODULE_NAME, "cmdInsurPurchase_Click")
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
   Set tmpData = New CgrdArray
   
   If IDList Is Nothing Then
      Set IDList = New CgrdArray
   End If
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   'Call LoadData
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS173 = Nothing
   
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

'======================================= BUTTON ================================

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

   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
      
  
   If flag = False Then
      Call GetResMsg(0, GetMsg(Missing_Data, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   mCancel = False
   Me.Hide
   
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

Private Sub grdData_Click()
On Error GoTo ErrHandle
Dim bChkAll As Boolean
Dim Index As Integer

   If grdData.row = 0 Then GoTo BEFORE_EXIT
   
   If val(grdData.value(COL.check + 1)) <> 0 Then
      mCArray(grdData.row, COL.check) = CHK_TRUE
   Else
      mCArray(grdData.row, COL.check) = CHK_FALSE
   End If
   
   For Index = 1 To mCArray.ItemCount
      If mCArray(Index, COL.check) <> "0" Then
      Else
         bChkAll = False
         Exit For
      End If
      
      bChkAll = True
   Next Index
   
   chkAll.value = IIf(bChkAll, 1, 0)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtInsurPurchase_Change()
'On Error GoTo ErrHandle
'
''   Call ClearGrid
'
'   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
'   mCArray.Clear
'   mCGridEx.Rebind
'
'   chkAll.value = 0
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtInsurPurchase_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub txtInsurPurchase_KeyPress(KeyAscii As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
'
'   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
'   mCArray.Clear
'   mCGridEx.Rebind
'
'   chkAll.value = 0
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtInsurPurchase_KeyPress")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
