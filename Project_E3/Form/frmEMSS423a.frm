VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS423a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาอะไหล่"
   ClientHeight    =   4935
   ClientLeft      =   60
   ClientTop       =   390
   ClientWidth     =   9630
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   9630
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   335
      Left            =   60
      TabIndex        =   1
      Top             =   4500
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ยกเลิก"
      Height          =   335
      Left            =   8455
      TabIndex        =   0
      Top             =   4560
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4455
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   7858
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   6
      Column(1)       =   "frmEMSS423a.frx":0000
      Column(2)       =   "frmEMSS423a.frx":0138
      Column(3)       =   "frmEMSS423a.frx":0234
      Column(4)       =   "frmEMSS423a.frx":0358
      Column(5)       =   "frmEMSS423a.frx":0480
      Column(6)       =   "frmEMSS423a.frx":077C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS423a.frx":08B4
      FormatStyle(2)  =   "frmEMSS423a.frx":0994
      FormatStyle(3)  =   "frmEMSS423a.frx":0AF0
      FormatStyle(4)  =   "frmEMSS423a.frx":0BA0
      FormatStyle(5)  =   "frmEMSS423a.frx":0C54
      FormatStyle(6)  =   "frmEMSS423a.frx":0D2C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS423a.frx":0DE4
   End
End
Attribute VB_Name = "frmEMSS423a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS423a"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ค้นหาอะไหล่"
Private Const SCREEN_ID = "EMSS423a"

Private Const CONST_COL_COUNT = 15
Private Const CONST_SELECT = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_MAKE_CODE = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_QUANTITY = 5
Private Const CONST_SEND_QUANTITY = 6
Private Const CONST_PART_REQ_ID = 7
Private Const CONST_PART_ID = 8
Private Const CONST_MAKE_NAME = 9
Private Const CONST_UNIT_PRICE = 10
Private Const CONST_PART_TYPE_ID = 11
Private Const CONST_PART_TYPE_CODE = 12
Private Const CONST_PART_TYPE_NAME = 13
Private Const CONST_PART_PAY_ID = 14

Private Const CONST_PASS_PART_COL_COUNT = 13
Private Const CONST_PASS_PART_REQ_DOC_NO = 0
Private Const CONST_PASS_PART_MAKE_CODE = 1
Private Const CONST_PASS_PART_CODE = 2
Private Const CONST_PASS_PART_NAME = 3
Private Const CONST_PASS_PART_TYPE_CODE = 4
Private Const CONST_PASS_PART_SEND_QUANTITY = 5
Private Const CONST_PASS_PART_UNIT_PRICE = 6
Private Const CONST_PASS_PART_REQ_ID = 7
Private Const CONST_PASS_PART_ID = 8
Private Const CONST_PASS_PART_MAKE_NAME = 9
Private Const CONST_PASS_PART_TYPE_ID = 10
Private Const CONST_PASS_PART_TYPE_NAME = 11
Private Const CONST_PASS_PART_PAY_ID = 12

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mCheckClick As Boolean

Private mSERVICE_PRIVATE_ID As String
Private mFLAG_FOR_JOB As String
Private pArray As CGrdArray
Private mblnCmdOK As Boolean

Public Property Get SelectOK() As Boolean
On Error GoTo ErrHandle

   SelectOK = mblnCmdOK
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectOK")
   err.Raise gErrhandler.LastErrNo, "PropGet_SelectOK", gErrhandler.LastErrMsg
End Property

Public Property Get pCArray() As CGrdArray
On Error GoTo ErrHandle

   Set pCArray = pArray
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_pCArray")
   err.Raise gErrhandler.LastErrNo, "PropGet_pCArray", gErrhandler.LastErrMsg
End Property

Public Property Let pCArray(ByVal pData As CGrdArray)
On Error GoTo ErrHandle

   Set pArray = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_pCArray")
   err.Raise gErrhandler.LastErrNo, "PropLet_pCArray", gErrhandler.LastErrMsg
End Property

Public Property Let SERVICE_PRIVATE_ID(ByVal pData As String)
On Error GoTo ErrHandle

   mSERVICE_PRIVATE_ID = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_SERVICE_PRIVATE_ID")
   err.Raise gErrhandler.LastErrNo, "PropLet_SERVICE_PRIVATE_ID", gErrhandler.LastErrMsg
End Property

Public Property Let FLAG_FOR_JOB(ByVal pData As String)
On Error GoTo ErrHandle

   mFLAG_FOR_JOB = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_FLAG_FOR_JOB")
   err.Raise gErrhandler.LastErrNo, "PropLet_FLAG_FOR_JOB", gErrhandler.LastErrMsg
End Property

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

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not AddData Then
      GoTo BEFORE_EXIT:
   End If
   
   mblnCmdOK = True
   
   Me.Hide
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   mblnCmdOK = False
   
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   Call InitGrid
   If Not ListPrivatePart Then
      GoTo BEFORE_EXIT
   End If
   cmdOK.Enabled = False
   Screen.MousePointer = vbDefault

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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่พ.1-04", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนในใบเบิก", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditModeOn, "จำนวนใช้ไป", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.ColumnFormat(CONST_SEND_QUANTITY + 1) = cfNumber

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True
   grdData.Columns(CONST_SEND_QUANTITY + 1).maxLength = 9
   Call mCGridEx.Prompt_Clear
   Call mCGridEx.Prompt_Add(CONST_SEND_QUANTITY + 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ListPrivatePart() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim mRecordCount As Long
   Dim pData() As String

   ListPrivatePart = False
   
   strServiceName = "E4_LstServicePrivatePart"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_PRIVATE_ID", mSERVICE_PRIVATE_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", mFLAG_FOR_JOB) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = Val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1
      pData(CONST_SELECT) = 0
      pData(CONST_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "DOC_NO", lngRow)
      pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE", lngRow)
      pData(CONST_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE", lngRow)
      pData(CONST_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", lngRow)
      pData(CONST_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "PAY_QUANTITY", lngRow)
      pData(CONST_SEND_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "SEND_QUANTITY", lngRow)
      pData(CONST_PART_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_REQ_ID", lngRow)
      pData(CONST_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_ID", lngRow)
      pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME", lngRow)
      pData(CONST_UNIT_PRICE) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE", lngRow), 2, True)
      pData(CONST_PART_TYPE_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_ID", lngRow)
      pData(CONST_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE", lngRow)
      pData(CONST_PART_TYPE_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_NAME", lngRow)
      pData(CONST_PART_PAY_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_PAY_ID", lngRow)
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   ListPrivatePart = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPrivatePart")
   err.Raise gErrhandler.LastErrNo, "ListPrivatePart", gErrhandler.LastErrMsg
End Function

Private Sub grdData_Click()
On Error GoTo ErrHandle

   Dim lngValue As Long
   Dim blnHaveSelect As Boolean
   Dim i As Long

   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If mCheckClick Then
      lngValue = Val(mCArray.data(grdData.RowIndex(grdData.row), CONST_SELECT))
      lngValue = (lngValue + 1) Mod 2
      mCArray.data(grdData.RowIndex(grdData.row), CONST_SELECT) = lngValue
      Call mCGridEx.RefreshRowIndex(grdData.RowIndex(grdData.row))
      
'--- For Disabled cmdAdd When No Have Check(Grid) ---
      If lngValue = 0 Then
         For i = 1 To mCArray.ItemCount
            If Val(mCArray.data(grdData.RowIndex(i), CONST_SELECT)) = 1 Then
               blnHaveSelect = True
               Exit For
            End If
         Next i
         If Not blnHaveSelect Then
            cmdOK.Enabled = False
         End If
      Else
         cmdOK.Enabled = True
      End If
'-------------------------------------------------------
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle

   mCheckClick = False
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.HitTest(X, Y) <> jgexHTCell Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ColFromPoint(X, Y).Index <> CONST_SELECT + 1 Then
      GoTo BEFORE_EXIT
   End If
   
   mCheckClick = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim blnHaveSelect As Boolean
Dim pData() As String
   
   AddData = False
   For i = 1 To mCArray.ItemCount
      If mCArray.data(grdData.RowIndex(i), CONST_SELECT) = 1 Then
         ReDim pData(CONST_PASS_PART_COL_COUNT - 1) As String
         blnHaveSelect = False
         For j = 1 To pArray.ItemCount
            If pArray.data(j, CONST_PASS_PART_PAY_ID) = mCArray.data(grdData.RowIndex(i), CONST_PART_PAY_ID) Then
               blnHaveSelect = True
               Exit For
            End If
         Next j
         If blnHaveSelect Then
            If Val(mCArray.data(grdData.RowIndex(i), CONST_SEND_QUANTITY)) > Val(mCArray.data(grdData.RowIndex(i), CONST_QUANTITY)) Then
               MsgBox GetMsg(Invalid_Data, "จำนวนใช้ไป"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If grdData.Enabled Then
                  grdData.row = i
                  grdData.SetFocus
               End If
               GoTo BEFORE_EXIT:
            End If
            
            If Val(mCArray.data(grdData.RowIndex(i), CONST_SEND_QUANTITY)) <= 0 Then
               MsgBox GetMsg(Invalid_Data, "จำนวนใช้ไป"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If grdData.Enabled Then
                  grdData.row = i
                  grdData.SetFocus
               End If
               GoTo BEFORE_EXIT:
            End If
            
            pArray.data(j, CONST_PASS_PART_SEND_QUANTITY) = mCArray.data(grdData.RowIndex(i), CONST_SEND_QUANTITY)
         Else
            If Val(mCArray.data(grdData.RowIndex(i), CONST_SEND_QUANTITY)) > Val(mCArray.data(grdData.RowIndex(i), CONST_QUANTITY)) Then
               MsgBox GetMsg(Invalid_Data, "จำนวนใช้ไป"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If grdData.Enabled Then
                  grdData.row = i
                  grdData.SetFocus
               End If
               GoTo BEFORE_EXIT:
            End If
            
            If Val(mCArray.data(grdData.RowIndex(i), CONST_SEND_QUANTITY)) <= 0 Then
               MsgBox GetMsg(Invalid_Data, "จำนวนใช้ไป"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If grdData.Enabled Then
                  grdData.row = i
                  grdData.SetFocus
               End If
               GoTo BEFORE_EXIT:
            End If
            
            pData(CONST_PASS_PART_REQ_DOC_NO) = mCArray.data(grdData.RowIndex(i), CONST_DOC_NO)
            pData(CONST_PASS_PART_MAKE_CODE) = mCArray.data(grdData.RowIndex(i), CONST_MAKE_CODE)
            pData(CONST_PASS_PART_CODE) = mCArray.data(grdData.RowIndex(i), CONST_PART_CODE)
            pData(CONST_PASS_PART_NAME) = mCArray.data(grdData.RowIndex(i), CONST_PART_NAME)
            pData(CONST_PASS_PART_TYPE_CODE) = mCArray.data(grdData.RowIndex(i), CONST_PART_TYPE_CODE)
            pData(CONST_PASS_PART_SEND_QUANTITY) = mCArray.data(grdData.RowIndex(i), CONST_SEND_QUANTITY)
            pData(CONST_PASS_PART_UNIT_PRICE) = Format_Number(mCArray.data(grdData.RowIndex(i), CONST_UNIT_PRICE), 2, True)
            pData(CONST_PASS_PART_REQ_ID) = mCArray.data(grdData.RowIndex(i), CONST_PART_REQ_ID)
            pData(CONST_PASS_PART_ID) = mCArray.data(grdData.RowIndex(i), CONST_PART_ID)
            pData(CONST_PASS_PART_MAKE_NAME) = mCArray.data(grdData.RowIndex(i), CONST_MAKE_NAME)
            pData(CONST_PASS_PART_TYPE_ID) = mCArray.data(grdData.RowIndex(i), CONST_PART_TYPE_ID)
            pData(CONST_PASS_PART_TYPE_NAME) = mCArray.data(grdData.RowIndex(i), CONST_PART_TYPE_NAME)
            pData(CONST_PASS_PART_PAY_ID) = mCArray.data(grdData.RowIndex(i), CONST_PART_PAY_ID)
            pArray.Add pData
         End If
      End If
   Next i
   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function
