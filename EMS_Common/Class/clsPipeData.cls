VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPipeData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'
' **********  Caution !! make sure [PipeType]  is not incorrect for your data  ************
'
'   ########### ตัวอย่าง PipeStyle = ColumnPipe ############
'   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
'   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'   Dim cls As clsPipeData
'   Set cls = New clsPipeData

'  ########### function init ต้องใช้เพื่อส่งค่าตัวแปรที่จำเป็นเข้าไป ############
'  ### PipeType -  1 ColumnPipe  =  col1|col1|col1|col1
'  ### PipeType -  2 RowPipe        =  col1|col2|col3|col4
'  ### rowCount  ค่า ROW_COUNT ที่ได้จาก service
'  ### colCount ควรเป็น จำนวน column ที่ใช้กำหนดตอน initGrid
'  ### lngSout เป็นตัวที่ออกมาจาก fx Call_Service  ที่ชื่อ param ของ fx  คือ "pSout"

'   If Not cls.init(gSaSc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If

'  ########### SetValue เพื่อกำหนดให้ class รับค่าจาก service  ############
'   Call cls.SetValue(CONST_PART_RETURN_ID, "PART_RETURN_ID")
'   Call cls.SetValue(CONST_DOC_NO, "DOC_NO")
'   Call cls.SetValue(CONST_DOC_DATE, "DOC_DATE")
'   Call cls.SetValue(CONST_REC_DATE, "REC_DATE")
'   Call cls.SetValue(CONST_FROM_SECTION, "FROM_SECTION")
'   Call cls.SetValue(CONST_TO_SECTION, "TO_SECTION")
'   Call cls.SetValue(CONST_REMARK, "REMARK")
'
'   mCArray.Clear
'   For i = 0 To lngRowCount - 1
'  ########### GetValue เพื่อรับค่าที่ผ่านการตัด pipe แล้วจาก class  ############
'      pData(CONST_PART_RETURN_ID) = cls.GetValue(CONST_PART_RETURN_ID)
'      pData(CONST_DOC_NO) = cls.GetValue(CONST_DOC_NO)
'      pData(CONST_DOC_DATE) = cls.GetValue(CONST_DOC_DATE)
'      pData(CONST_REC_DATE) = cls.GetValue(CONST_REC_DATE)
'      pData(CONST_FROM_SECTION) = cls.GetValue(CONST_FROM_SECTION)
'      pData(CONST_TO_SECTION) = cls.GetValue(CONST_TO_SECTION)
'      pData(CONST_REMARK) = cls.GetValue(CONST_REMARK)
'
'      If Not mCArray.Add(pData) Then
'         GoTo BEFORE_EXIT
'      End If
'   Next i
'#########################

'   ########### ตัวอย่าง PipeStyle = RowPipe ############
'   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT_1"))
'   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT_1"))
'
'   ReDim pData(lngColCount - 1) As String
'
'   Dim cls As clsPipeData
'   Set cls = New clsPipeData
'
'   If Not cls.init(gSaSc, RowPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   mCArray2.Clear
'   For i = 0 To lngRowCount - 1
'      Call cls.SetValue(i, "RECORD_1")
'      For j = 0 To lngColCount - 1
'         Select Case j
'            Case CONST_PART_REQ_ID
'               pData(CONST_PART_REQ_ID) = cls.GetValue(i)
'            Case CONST_F104_NO
'               pData(CONST_F104_NO) = cls.GetValue(i)
'            Case CONST_F104_DATE
'               pData(CONST_F104_DATE) = UserDateToThai(cls.GetValue(i))
'         End Select
'      Next j
'
'      If Not mCArray2.Add(pData) Then
'         GoTo BEFORE_EXIT
'      End If
'   Next i
'
'   mCGridEx2.Rebind
'#########################
Const MODULE_NAME As String = "clsPipeData"

Public Enum Enum_PipeType
   ColumnPipe = 0
   RowPipe = 1
End Enum

Private mSaSc As SASc_5
Private mCollection As Collection
Private mCgrdArray As CgrdArray
Private mRowCount As Long
Private mColCount As Long
Private mSout As Long
Private mPipeType As Enum_PipeType
Private mRow As Long
Private mInitOK As Boolean
Private mMsgShowOK As Boolean

Private mStart() As Long
Private mString() As String
Private mEof() As Boolean

' **********  Caution !! make sure [PipeType]  is not incorrect for your data  ************
' **********  Caution !!  [colCount] should be the one that sync with grid ************   [eg. CONST_COL_COUNT]
Public Function init(ByVal gSaSc As SASc_5, ByVal pipeType As Enum_PipeType, ByVal Rowcount As Long, ByVal colCount As Long, ByVal pSout As Long) As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   init = False
   
   If Rowcount = 0 Then
      GoTo BEFORE_EXIT
   ElseIf colCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If pipeType = ColumnPipe Then
      ReDim mStart(colCount) As Long
      ReDim mString(colCount) As String
      ReDim mEof(colCount) As Boolean
      For i = 0 To colCount - 1
         mStart(i) = 1
      Next i
   ElseIf pipeType = RowPipe Then
      ReDim mStart(Rowcount) As Long
      ReDim mString(Rowcount) As String
      ReDim mEof(Rowcount) As Boolean
      For i = 0 To Rowcount - 1
         mStart(i) = 1
      Next i
      mRow = 0
   End If
   
   Set mSaSc = gSaSc
   mPipeType = pipeType
   mRowCount = Rowcount
   mColCount = colCount
   mSout = pSout
   
   init = True
   mInitOK = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init")
   err.Raise gErrhandler.LastErrNo, "init", gErrhandler.LastErrMsg
End Function
   
Public Sub SetValue(ByVal gSequence As Long, ByVal gName As String)
On Error GoTo ErrHandle
      
      If Not mInitOK Then
         If Not mMsgShowOK Then
            MsgBox "ยังไม่ได้ใช้ function init [clsPipeData]", vbCritical, MSG_TITLE_CRITICAL
            mMsgShowOK = True
         End If
         GoTo BEFORE_EXIT
      End If
      
      Select Case mPipeType
         Case ColumnPipe
            mString(gSequence) = SASDGetValue(mSaSc, mSout, gName)
         Case RowPipe
            mString(gSequence) = SASDGetValue_Array(mSaSc, mSout, gName, mRow)
            mRow = mRow + 1
      End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetValue")
   err.Raise gErrhandler.LastErrNo, "SetValue", gErrhandler.LastErrMsg
End Sub

Public Function GetValue(ByVal gSequence As Long) As String
On Error GoTo ErrHandle
   
   If Not mInitOK Then
      If Not mMsgShowOK Then
         MsgBox "ยังไม่ได้ใช้ function init [clsPipeData]", vbCritical, MSG_TITLE_CRITICAL
         mMsgShowOK = True
      End If
      GetValue = ""
      GoTo BEFORE_EXIT
   End If
   
   GetValue = GetParam(mString(gSequence), mStart(gSequence), mEof(gSequence))

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValue")
   err.Raise gErrhandler.LastErrNo, "GetValue", gErrhandler.LastErrMsg
End Function


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mCollection = New Collection
   Set mCgrdArray = New CgrdArray
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set mCollection = Nothing
   Set mCgrdArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub
