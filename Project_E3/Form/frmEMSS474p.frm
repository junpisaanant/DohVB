VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS474p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เลือกรายการคืนอะไหล่"
   ClientHeight    =   2955
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   9750
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2955
   ScaleWidth      =   9750
   StartUpPosition =   1  'CenterOwner
   Begin EMS.SmartTextBox txtFillIn 
      Height          =   315
      Left            =   3390
      TabIndex        =   4
      Top             =   90
      Width           =   1305
      _extentx        =   2302
      _extenty        =   556
      borderstyle     =   0
      bordercolor     =   0
      disableforecolor=   0
      maxlength       =   100
      maxvalue        =   999999999
      scrollbars      =   0
      tabonenter      =   0
      text            =   ""
      id              =   ""
      fixlength       =   0
      textfont        =   "frmEMSS474p.frx":0000
      textfont        =   "frmEMSS474p.frx":002C
   End
   Begin VB.CheckBox chkSelectAll 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด"
      Height          =   255
      Left            =   420
      TabIndex        =   3
      Top             =   120
      Width           =   1455
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   2445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8400
      TabIndex        =   2
      Top             =   2445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   1860
      Left            =   60
      TabIndex        =   0
      Top             =   480
      Width           =   9555
      _ExtentX        =   16854
      _ExtentY        =   3281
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS474p.frx":0058
      FormatStyle(2)  =   "frmEMSS474p.frx":01B4
      FormatStyle(3)  =   "frmEMSS474p.frx":0264
      FormatStyle(4)  =   "frmEMSS474p.frx":0318
      FormatStyle(5)  =   "frmEMSS474p.frx":03F0
      FormatStyle(6)  =   "frmEMSS474p.frx":04A8
      FormatStyle(7)  =   "frmEMSS474p.frx":0588
      ImageCount      =   0
      PrinterProperties=   "frmEMSS474p.frx":05A8
   End
   Begin VB.Label lblFillIn 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "บรรจุใน"
      Height          =   195
      Left            =   2730
      TabIndex        =   5
      Top             =   150
      Width           =   585
   End
End
Attribute VB_Name = "frmEMSS474p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS474p"
Private Const TITLE_NAME = "เลือกรายการคืนอะไหล่"
Private Const SCREEN_ID = "EMSS474p"

Private mCArray As CgrdArray
Private mCArrayM As CgrdArray
Private mCGridEx As CGridEX

Private mConfirm As Boolean
Private mPartReqID As String
Private mDocNo As String
Private mPartReturnId As String
Private mFlagProcessBySystem As Boolean
Private mSelectedData() As String
Private mSelectedQTY As Integer
Private mFillin As String
Private mFlagKeyPressOK As Boolean

Private Enum COL
    C_CHECKBOX = 0
    C_PART_TYPE_CODE
    C_MAKE_CODE
    C_PART_CODE
    C_PART_NAME
    C_UNIT_SHORT_NAME
    C_QUANTITY
    C_REMAIN_QTY
    C_UNIT_PRICE
    C_RETURN_QUANTITY
    C_PART_ID
    C_MAKE_NAME
    C_PART_TYPE_NAME
    C_PART_PAY_ID
    C_COUNT
End Enum

Private Const CONST_M_RETURN_QUANTITY = COL.C_RETURN_QUANTITY
Private Const CONST_M_PART_PAY_ID = COL.C_PART_PAY_ID

'###############################################
'##                                              Property                                                   ##
'###############################################

Public Property Get GetConfirm() As Boolean
   GetConfirm = mConfirm
End Property

Public Property Let SetPartReqID(id As String)
   mPartReqID = id
End Property

Public Property Let SetDocNo(DocNo As String)
   mDocNo = DocNo
End Property

Public Property Let SetPartReturnId(PartReturnId As String)
   mPartReturnId = PartReturnId
End Property

Public Property Get GetCArray() As CgrdArray
   Set GetCArray = mCArray
End Property

Public Property Set SetCArray(CgrdArray As CgrdArray)
   Set mCArrayM = CgrdArray
End Property

Public Property Get GetFill_In() As String
   GetFill_In = mFillin
End Property

Public Property Let SetFill_In(fill_in As String)
   mFillin = fill_in
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me, True, True)
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   cmdChoose.Enabled = False
   Screen.MousePointer = vbDefault
   
   Call InitGrid
   Call SetTabIndex
   Call SetInitControlProperty
   Call ListPartReqDetail
   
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

   Set mLock = Nothing
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   For i = mCArray.ItemCount To 1 Step -1
      If mCArray.data(i, COL.C_CHECKBOX) = "0" Or mCArray.data(i, COL.C_CHECKBOX) = "" Then
         mCArray.Remove (i)
      End If
   Next i
   
   mConfirm = True
   mFillin = Trim$(txtFillIn.Text)
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mFillin = ""
   mConfirm = False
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub chkSelectAll_Click()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   If mFlagProcessBySystem Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      Select Case chkSelectAll.value
         Case 0
            mCArray.data(i, COL.C_CHECKBOX) = 0
            cmdChoose.Enabled = False
            
         Case 1
            mCArray.data(i, COL.C_CHECKBOX) = 1
            cmdChoose.Enabled = True
         
      End Select
   Next i
   
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkSelectAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Change()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim checkAll As Boolean
   Dim checkAtLeastOne As Boolean
   
   If grdData.COL <> COL.C_CHECKBOX + 1 Then
      GoTo BEFORE_EXIT
   End If
   

   mFlagProcessBySystem = True
   mCArray.data(grdData.row, COL.C_CHECKBOX) = grdData.value(COL.C_CHECKBOX + 1)
   
   checkAll = True
   checkAtLeastOne = False
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, COL.C_CHECKBOX) = "0" Or mCArray.data(i, COL.C_CHECKBOX) = "" Then
         checkAll = False
      Else
         checkAtLeastOne = True
      End If
   Next i
   
   If checkAll Then
      chkSelectAll.value = 1
   Else
      chkSelectAll.value = 0
   End If
   
   If checkAtLeastOne Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
   End If
             
   mFlagProcessBySystem = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> vbKeyBack Then
      KeyAscii = 0
      mFlagKeyPressOK = False
      GoTo BEFORE_EXIT
   End If
   
   If KeyAscii <> vbKeyBack Then
      If Len(grdData.value(COL.C_RETURN_QUANTITY + 1)) = 6 Then
         KeyAscii = 0
         mFlagKeyPressOK = False
         GoTo BEFORE_EXIT
      End If
   End If
     
   mFlagKeyPressOK = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   If Not mFlagKeyPressOK Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.data(grdData.row, COL.C_RETURN_QUANTITY) = Format_Number(grdData.value(COL.C_RETURN_QUANTITY + 1), 0, True)
   
BEFORE_EXIT:
   mFlagKeyPressOK = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim index As Integer
   
   index = 0
   chkSelectAll.TabIndex = index
   index = index + 1
   txtFillIn.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   cmdChoose.TabIndex = index
   index = index + 1
   cmdClose.TabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtFillIn.maxLength = 20

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่จ่าย", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนคงเหลือที่สามารถคืนได้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "จำนวนที่คืน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_PAY_ID", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)
   Call mCGridEx.Rebind
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = True
   
   grdData.FormatStyles.Add("GrdExColor").BackColor = &HD1F1F0
   grdData.Columns(COL.C_RETURN_QUANTITY + 1).CellStyle = "GrdExColor"
   grdData.Columns(COL.C_RETURN_QUANTITY + 1).Format = "########0"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ListPartReqDetail() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strDOH_NO As String
   Dim strPART_PAY_ID As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   ListPartReqDetail = False
   
   strServiceName = "E3_LstPartReqDtl"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Len(Trim$(mPartReqID)) <> 0 Then
      If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID", Trim$(mPartReqID)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", Trim$(mPartReturnId)) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(mDocNo)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(COL.C_COUNT - 1) As String
   ReDim aStart(COL.C_COUNT - 1) As Long
   ReDim aString(COL.C_COUNT - 1) As String
   ReDim aEof(COL.C_COUNT - 1) As Boolean
   
   For i = 0 To COL.C_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(COL.C_PART_TYPE_CODE) = SASDGetValue(gSASc, lngSout, "PART_TYPE_CODE")
   aString(COL.C_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
   aString(COL.C_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
   aString(COL.C_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
   aString(COL.C_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(COL.C_QUANTITY) = SASDGetValue(gSASc, lngSout, "PAY_QUANTITY")
   aString(COL.C_REMAIN_QTY) = SASDGetValue(gSASc, lngSout, "REMAIN_QTY")
   aString(COL.C_UNIT_PRICE) = SASDGetValue(gSASc, lngSout, "UNIT_PRICE")
   aString(COL.C_RETURN_QUANTITY) = SASDGetValue(gSASc, lngSout, "RETURN_QUANTITY")
   aString(COL.C_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
   aString(COL.C_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   aString(COL.C_PART_TYPE_NAME) = SASDGetValue(gSASc, lngSout, "PART_TYPE_NAME")
   aString(COL.C_PART_PAY_ID) = SASDGetValue(gSASc, lngSout, "PART_PAY_ID")
   
   For i = 0 To lngRowCount - 1
   
      strPART_PAY_ID = GetParam(aString(COL.C_PART_PAY_ID), aStart(COL.C_PART_PAY_ID), aEof(COL.C_PART_PAY_ID))
      
      pData(COL.C_PART_TYPE_CODE) = GetParam(aString(COL.C_PART_TYPE_CODE), aStart(COL.C_PART_TYPE_CODE), aEof(COL.C_PART_TYPE_CODE))
      pData(COL.C_MAKE_CODE) = GetParam(aString(COL.C_MAKE_CODE), aStart(COL.C_MAKE_CODE), aEof(COL.C_MAKE_CODE))
      pData(COL.C_PART_CODE) = GetParam(aString(COL.C_PART_CODE), aStart(COL.C_PART_CODE), aEof(COL.C_PART_CODE))
      pData(COL.C_PART_NAME) = GetParam(aString(COL.C_PART_NAME), aStart(COL.C_PART_NAME), aEof(COL.C_PART_NAME))
      pData(COL.C_UNIT_SHORT_NAME) = GetParam(aString(COL.C_UNIT_SHORT_NAME), aStart(COL.C_UNIT_SHORT_NAME), aEof(COL.C_UNIT_SHORT_NAME))
      pData(COL.C_QUANTITY) = GetParam(aString(COL.C_QUANTITY), aStart(COL.C_QUANTITY), aEof(COL.C_QUANTITY))
      pData(COL.C_REMAIN_QTY) = GetParam(aString(COL.C_REMAIN_QTY), aStart(COL.C_REMAIN_QTY), aEof(COL.C_REMAIN_QTY))
      pData(COL.C_UNIT_PRICE) = Format_Number(GetParam(aString(COL.C_UNIT_PRICE), aStart(COL.C_UNIT_PRICE), aEof(COL.C_UNIT_PRICE)))
      pData(COL.C_RETURN_QUANTITY) = GetParam(aString(COL.C_RETURN_QUANTITY), aStart(COL.C_RETURN_QUANTITY), aEof(COL.C_RETURN_QUANTITY))
      pData(COL.C_PART_ID) = GetParam(aString(COL.C_PART_ID), aStart(COL.C_PART_ID), aEof(COL.C_PART_ID))
      pData(COL.C_MAKE_NAME) = GetParam(aString(COL.C_MAKE_NAME), aStart(COL.C_MAKE_NAME), aEof(COL.C_MAKE_NAME))
      pData(COL.C_PART_TYPE_NAME) = GetParam(aString(COL.C_PART_TYPE_NAME), aStart(COL.C_PART_TYPE_NAME), aEof(COL.C_PART_TYPE_NAME))
      pData(COL.C_PART_PAY_ID) = strPART_PAY_ID
      
      If mCArrayM.ItemCount > 0 Then
         pData(COL.C_CHECKBOX) = "0"
         For j = 1 To mCArrayM.ItemCount
            If mCArrayM.data(j, CONST_M_PART_PAY_ID) = strPART_PAY_ID Then
               pData(COL.C_CHECKBOX) = "1"
               pData(COL.C_RETURN_QUANTITY) = mCArrayM.data(j, CONST_M_RETURN_QUANTITY)
               cmdChoose.Enabled = True
            End If
         Next j
      Else
         pData(COL.C_CHECKBOX) = "0"
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   
   Next i
   
   mCGridEx.Rebind
   
   If mCArray.ItemCount > 0 Then
      chkSelectAll.Enabled = True
   Else
      chkSelectAll.Enabled = False
   End If
   
   txtFillIn.Text = mFillin
   
   ListPartReqDetail = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchReturn")
   err.Raise gErrhandler.LastErrNo, "SearchReturn", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim i As Integer
   Dim quantity As Integer
   Dim retQuantity As Integer
   
   ValidateData = False
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, COL.C_CHECKBOX) = "1" Or mCArray.data(i, COL.C_CHECKBOX) = "-1" Then
         quantity = val(mCArray.data(i, COL.C_REMAIN_QTY))
         retQuantity = val(mCArray.data(i, COL.C_RETURN_QUANTITY))
         If mCArray.data(i, COL.C_RETURN_QUANTITY) = "" Then
            MsgBox GetMsg(Missing_Data, "จำนวนที่คืน"), vbExclamation, MSG_TITLE_EXCLAMATION
            grdData.SetFocus
            grdData.row = i
            grdData.COL = 0
            grdData.COL = COL.C_RETURN_QUANTITY + 1
            GoTo BEFORE_EXIT
         ElseIf retQuantity <= 0 Then
            MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน", " (จำนวนที่คืนต้องมากกว่า 0)"), vbExclamation, MSG_TITLE_EXCLAMATION
            grdData.SetFocus
            grdData.row = i
            grdData.COL = 0
            grdData.COL = COL.C_RETURN_QUANTITY + 1
            GoTo BEFORE_EXIT
         ElseIf retQuantity > quantity Then
            MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน", " (จำนวนที่คืนต้องไม่มากกว่าจำนวนคงเหลือที่สามารถคืนได้)"), vbExclamation, MSG_TITLE_EXCLAMATION
            grdData.SetFocus
            grdData.row = i
            grdData.COL = 0
            grdData.COL = COL.C_RETURN_QUANTITY + 1
            GoTo BEFORE_EXIT
         End If
      End If
   Next i

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
