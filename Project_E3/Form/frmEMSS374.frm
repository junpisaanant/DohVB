VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS374 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายการ Mapping น้ำมันของหน่วยงาน"
   ClientHeight    =   4890
   ClientLeft      =   2700
   ClientTop       =   3000
   ClientWidth     =   8895
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4890
   ScaleWidth      =   8895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7710
      TabIndex        =   2
      Top             =   4470
      Width           =   1100
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   90
      TabIndex        =   1
      Top             =   4470
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4380
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   8820
      _ExtentX        =   15558
      _ExtentY        =   7726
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
      FormatStyle(1)  =   "frmEMSS374.frx":0000
      FormatStyle(2)  =   "frmEMSS374.frx":015C
      FormatStyle(3)  =   "frmEMSS374.frx":020C
      FormatStyle(4)  =   "frmEMSS374.frx":02C0
      FormatStyle(5)  =   "frmEMSS374.frx":0398
      FormatStyle(6)  =   "frmEMSS374.frx":0450
      FormatStyle(7)  =   "frmEMSS374.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS374.frx":0550
   End
End
Attribute VB_Name = "frmEMSS374"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS374"
Private Const FORM_TITLE = "รายการ Mapping น้ำมันของหน่วยงาน"
Private Const SCREEN_ID = "EMSS374"
Private mLock As clsLockUI

Private mCGridEx As CGridEX
Private mCArray As CGrdArray

Private Const CONST_COL_COUNT = 14

Private Const CONST_PART_CODE = 0
Private Const CONST_PART_NAME = 1
Private Const CONST_PART_TYPE_NAME = 2
Private Const CONST_UNIT_SHORT_NAME = 3
Private Const CONST_MAKE_CODE = 4
Private Const CONST_MAKE_NAME = 5
Private Const CONST_PART_MODEL = 6
Private Const CONST_MAP_QTY = 7
Private Const CONST_COMPARE_UNIT_DESC = 8
Private Const CONST_PART_ID = 9
Private Const CONST_PART_TYPE_CODE = 10
Private Const CONST_UNIT_CODE = 11
Private Const CONST_PETROL_GRADE_ID = 12
Private Const CONST_MAKE_ID = 13

Private mPetrolGradeID As String
Private mData() As String
Private mSelected As Boolean

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let PetrolGradeID(id As String)
   mPetrolGradeID = id
End Property

Public Property Get DataM(index As Integer) As String
   DataM = mData(index)
End Property

Public Property Get Selected() As Boolean
   Selected = mSelected
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty
   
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
   'Set frmEMSS374 = Nothing
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ChooseClick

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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   mSelected = False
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ChooseClick
   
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
   cmdChoose.Enabled = False
   
   Call ListPetrolMapForReturn
   
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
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

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is CommandButton Then
         obj.TabStop = True
      End If
   Next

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
   Set mCArray = New CGrdArray
   
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนตามหน่วยนับชนิดน้ำมัน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คำอธิบายเปรียบเทียบหน่วยนับ", 5, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)
   Call mCGridEx.Rebind
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ListPetrolMapForReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim cls As clsPipeData

   ListPetrolMapForReturn = False
   
   strServiceName = "E3_LstPetrolMapForReturn"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", mPetrolGradeID) Then
      GoTo BEFORE_EXIT
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, lngColCount, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_PART_ID, "PART_ID")
      Call .SetValue(CONST_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_PART_TYPE_CODE, "PART_TYPE_CODE")
      Call .SetValue(CONST_PART_TYPE_NAME, "PART_TYPE_NAME")
      Call .SetValue(CONST_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_MAKE_ID, "MAKE_ID")
      Call .SetValue(CONST_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(CONST_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(CONST_PART_MODEL, "PART_MODEL")
      Call .SetValue(CONST_PETROL_GRADE_ID, "PETROL_GRADE_ID")
      Call .SetValue(CONST_MAP_QTY, "MAP_QTY")
      Call .SetValue(CONST_COMPARE_UNIT_DESC, "COMPARE_UNIT_DESC")
   
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_PART_ID) = .GetValue(CONST_PART_ID)
         pData(CONST_PART_CODE) = .GetValue(CONST_PART_CODE)
         pData(CONST_PART_NAME) = .GetValue(CONST_PART_NAME)
         pData(CONST_PART_TYPE_CODE) = .GetValue(CONST_PART_TYPE_CODE)
         pData(CONST_PART_TYPE_NAME) = .GetValue(CONST_PART_TYPE_NAME)
         pData(CONST_UNIT_CODE) = .GetValue(CONST_UNIT_CODE)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_MAKE_ID) = .GetValue(CONST_MAKE_ID)
         pData(CONST_MAKE_CODE) = .GetValue(CONST_MAKE_CODE)
         pData(CONST_MAKE_NAME) = .GetValue(CONST_MAKE_NAME)
         pData(CONST_PART_MODEL) = .GetValue(CONST_PART_MODEL)
         pData(CONST_PETROL_GRADE_ID) = .GetValue(CONST_PETROL_GRADE_ID)
         pData(CONST_MAP_QTY) = Format_Number(.GetValue(CONST_MAP_QTY), 2, True)
         pData(CONST_COMPARE_UNIT_DESC) = .GetValue(CONST_COMPARE_UNIT_DESC)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.Enabled = True
   End If
   
   ListPetrolMapForReturn = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolMapForReturn")
   err.Raise gErrhandler.LastErrNo, "ListPetrolMapForReturn", gErrhandler.LastErrMsg
End Function

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   i = grdData.row
   If i <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   ReDim mData(CONST_COL_COUNT) As String
   
   mData(CONST_PART_ID) = mCArray(i, CONST_PART_ID)
   mData(CONST_PART_CODE) = mCArray(i, CONST_PART_CODE)
   mData(CONST_PART_NAME) = mCArray(i, CONST_PART_NAME)
   mData(CONST_PART_TYPE_CODE) = mCArray(i, CONST_PART_TYPE_CODE)
   mData(CONST_PART_TYPE_NAME) = mCArray(i, CONST_PART_TYPE_NAME)
   mData(CONST_UNIT_CODE) = mCArray(i, CONST_UNIT_CODE)
   mData(CONST_UNIT_SHORT_NAME) = mCArray(i, CONST_UNIT_SHORT_NAME)
   mData(CONST_MAKE_ID) = mCArray(i, CONST_MAKE_ID)
   mData(CONST_MAKE_CODE) = mCArray(i, CONST_MAKE_CODE)
   mData(CONST_MAKE_NAME) = mCArray(i, CONST_MAKE_NAME)
   mData(CONST_PART_MODEL) = mCArray(i, CONST_PART_MODEL)
   mData(CONST_PETROL_GRADE_ID) = mCArray(i, CONST_PETROL_GRADE_ID)
   mData(CONST_MAP_QTY) = mCArray(i, CONST_MAP_QTY)
   mData(CONST_COMPARE_UNIT_DESC) = mCArray(i, CONST_COMPARE_UNIT_DESC)
   
   mSelected = True
   Unload Me
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub
