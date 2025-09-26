VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CgrdArray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'-------------------------------------------------------------------------------------------------------------------
'  Programmer  : Opas Akkrajun
'  Create Date : 30/01/2004
'  File Name   : CGrdArray2
'  Description : Modify from CGrdArray
'  independency: C:\WINNT\System32\scrrun.dll
'-------------------------------------------------------------------------------------------------------------------


Private Const MODULE_NAME = "CgrdArray"
Private Const CHUNK_PRIMARY = 256
Private Const CHUNK_EXTEN = 4096
Private Type TRowData
   data As Variant
End Type


Private m_RowData() As TRowData
Private m_colRow As Collection
Private m_SearchIndex As Collection

Private m_colRowGarbage() As Long
Private m_GarbageIdx As Long

Private m_lArraySize As Long
Private m_lColCount As Long
Private m_RecreateIndex  As Boolean
Private m_isDirty As Boolean
Private m_lIndexCol As Long

Public Property Get isDirty() As Boolean
On Error GoTo 0
   isDirty = m_isDirty
End Property

Public Property Let isDirty(ByVal p As Boolean)
On Error GoTo 0
   m_isDirty = p
End Property


Public Function AddEx(ParamArray data()) As Boolean
Dim L As Long, lCol As Long
Dim tdata() As String
   ReDim tdata(0 To m_lColCount - 1)
   lCol = IIf(UBound(data) >= m_lColCount, m_lColCount - 1, UBound(data))
   For L = 0 To lCol
      tdata(L) = data(L)
   Next L
   AddEx = Add(tdata)
End Function



Public Function AddDummy() As Boolean
Dim tdata
'Dim i As Long
   ReDim tdata(0 To m_lColCount - 1)
'   For i = 0 To m_lColCount - 1
'      tdata(i) = ""
'   Next i
   AddDummy = Add(tdata)
End Function


Public Function FindItem(ByVal pcol As Long, ByVal pData As String, Optional ByVal pStartRow = 1) As Long
On Error GoTo ErrHandle
'Return first row to find
'return 0 on fail
Dim lCount As Long
Dim L As Long
Dim s As String
   FindItem = 0
   
   lCount = Me.ItemCount
   If lCount = 0 Or pStartRow > lCount Or pcol >= Me.ColumnCount Then Exit Function
   If pcol = m_lIndexCol Then
      If m_RecreateIndex Then MakeIndex
      On Error Resume Next
      s = m_SearchIndex.Item("#KEY#" & pData)
      FindItem = val(s)
   Else
      For L = pStartRow To lCount
         If data(L, pcol) = pData Then
            FindItem = L
            Exit For
         End If
      Next L
   End If
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "FindItem", Error$
End Function


Public Function FindPattern(ByVal pcol As Long, ByVal pData As String, Optional ByVal pStartRow = 1) As Long
On Error GoTo ErrHandle
'Return first row to find
'return 0 on fail
Dim lCount As Long
Dim L As Long
Dim s As String
Dim strlen As Long
   FindPattern = 0
   
   lCount = Me.ItemCount
   If lCount = 0 Or pStartRow > lCount Or pcol >= Me.ColumnCount Then Exit Function
   strlen = Len(pData)
   For L = 1 To lCount
      If Left(data(L, pcol), strlen) = pData Then
         FindPattern = L
         Exit For
      End If
   Next L
   
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "FindItem", Error$
End Function


Public Property Get ColumnCount() As Long
On Error GoTo ErrHandle
      
   ColumnCount = m_lColCount
      
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Get_ColumnCount", Error$
End Property

Public Property Get IndexColumn() As Long
   IndexColumn = m_lIndexCol
End Property

Public Property Let IndexColumn(ByVal pData As Long)
   m_lIndexCol = pData
   m_RecreateIndex = True
End Property


Private Sub MakeIndex()
On Error Resume Next
Dim i As Long
Dim s As String
   Set m_SearchIndex = Nothing
   Set m_SearchIndex = New Collection
   For i = 1 To Me.ItemCount
      s = Me.data(i, m_lIndexCol)
      Call m_SearchIndex.Add(CStr(i), "#KEY#" & s)
   Next i
End Sub


Public Sub MoveRow(ByVal DesRow As Long, ByVal SrcRow As Long)
On Error GoTo ErrHandle
Dim idx1 As Long, idx2 As Long, Direction As Long
Dim i As Long
Dim tmp As Variant
   If DesRow <= 0 Or DesRow > m_colRow.Count Then Exit Sub
   If SrcRow <= 0 Or SrcRow > m_colRow.Count Then Exit Sub
   If DesRow = SrcRow Then Exit Sub
   
   
   If DesRow > SrcRow Then
      Direction = 1
   Else
      Direction = -1
   End If
   
   idx1 = val(m_colRow.Item(SrcRow))
   tmp = m_RowData(idx1).data
   For i = SrcRow To DesRow - Direction Step Direction
      idx1 = val(m_colRow.Item(i))
      idx2 = val(m_colRow.Item(i + Direction))
      m_RowData(idx1).data = m_RowData(idx2).data
   Next i
   idx1 = val(m_colRow.Item(DesRow))
   m_RowData(idx1).data = tmp

   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Property_Get_Data", Error$
End Sub

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   m_lArraySize = CHUNK_PRIMARY
   Set m_SearchIndex = New Collection
   Set m_colRow = New Collection
   ReDim m_colRowGarbage(1 To m_lArraySize)
   m_GarbageIdx = m_lArraySize
   Call Clear
   
   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Class_Initialize", Error$
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Erase m_RowData
   Erase m_colRowGarbage
   
   Set m_SearchIndex = Nothing
   Set m_colRow = Nothing
   
   
   
   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Class_Terminate", Error$
End Sub

Public Sub Init(ByVal colCount As Long, Optional ByVal pIndexColumn = -1)
On Error GoTo ErrHandle
   m_lColCount = colCount
   m_lIndexCol = pIndexColumn
   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Init", Error$
End Sub

Public Sub Clear()
On Error GoTo ErrHandle
Dim i As Long, xx As Long
   Set m_colRow = Nothing
   Set m_colRow = New Collection
   Set m_SearchIndex = Nothing
   Set m_SearchIndex = New Collection
   Erase m_RowData
   Erase m_colRowGarbage
   
   m_RecreateIndex = True
   m_isDirty = False
   ReDim m_RowData(1 To m_lArraySize)
   ReDim m_colRowGarbage(1 To m_lArraySize)
   For i = 1 To m_lArraySize
      m_colRowGarbage(i) = m_lArraySize - i + 1
   Next i
   m_GarbageIdx = m_lArraySize
   
   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Clear", Error$
End Sub

Public Function Add(pData As Variant) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, xx As Long
   Dim Row As Long

   Add = False
   If m_GarbageIdx = 0 Then
      ReDim Preserve m_colRowGarbage(1 To (m_lArraySize + CHUNK_EXTEN))
      For i = 1 To CHUNK_EXTEN
         m_colRowGarbage(i) = m_lArraySize + (CHUNK_EXTEN - i) + 1
      Next i
      m_lArraySize = m_lArraySize + CHUNK_EXTEN
      m_GarbageIdx = CHUNK_EXTEN
      ReDim Preserve m_RowData(1 To m_lArraySize)
   End If
   On Error Resume Next
   Row = m_colRowGarbage(m_GarbageIdx)
   If Row = 0 Then Exit Function
   ReDim m_RowData(Row).data(0 To m_lColCount - 1)
   
   For i = 0 To m_lColCount - 1
      m_RowData(Row).data(i) = pData(i)
   Next i
   
'   xx = 0
'   While ((m_lColCount - xx) \ 10) > 0
'      m_RowData(Row).data(xx) = pData(xx)
'      m_RowData(Row).data(xx + 1) = pData(xx + 1)
'      m_RowData(Row).data(xx + 2) = pData(xx + 2)
'      m_RowData(Row).data(xx + 3) = pData(xx + 3)
'      m_RowData(Row).data(xx + 4) = pData(xx + 4)
'      m_RowData(Row).data(xx + 5) = pData(xx + 5)
'      m_RowData(Row).data(xx + 6) = pData(xx + 6)
'      m_RowData(Row).data(xx + 7) = pData(xx + 7)
'      m_RowData(Row).data(xx + 8) = pData(xx + 8)
'      m_RowData(Row).data(xx + 9) = pData(xx + 9)
'      xx = xx + 10
'   Wend
'   For i = xx + 1 To m_lColCount - 1
'      m_RowData(Row).data(i) = pData(i)
'   Next i

   m_GarbageIdx = m_GarbageIdx - 1
   m_colRow.Add CStr(Row), "KEY" & Row
   m_RecreateIndex = True
   m_isDirty = True
   Add = True
   
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "Add", Error$
End Function

Public Function Remove(ByVal Row As Long) As Boolean
On Error GoTo ErrHandle
Dim R As Long
   Remove = False
   On Error Resume Next
   R = val(m_colRow.Item(Row))
   If R = 0 Then Exit Function
   m_colRow.Remove (Row)
   m_GarbageIdx = m_GarbageIdx + 1
   m_colRowGarbage(m_GarbageIdx) = R
   m_RecreateIndex = True
   m_isDirty = True
   Remove = True
   
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "Remove", Error$
End Function

Public Property Get data(ByVal Row As Long, ByVal col As Variant) As String
Attribute data.VB_UserMemId = 0
On Error GoTo ErrHandle
Dim L As Long
Dim ColIdx As Long
Dim s As String
   If Row <= 0 Or Row > m_colRow.Count Then Exit Property
   If ColIdx < 0 Or ColIdx >= m_lColCount Then Exit Property
   L = val(m_colRow.Item(Row))
   If L = 0 Then Exit Property
   data = m_RowData(L).data(col)
   
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Get_Data", Error$
End Property

Public Property Let data(ByVal Row As Long, ByVal col As Variant, ByVal pData As String)
On Error GoTo ErrHandle
Dim L As Long
Dim ColIdx As Long
Dim s As String
   If Row <= 0 Or Row > m_colRow.Count Then Exit Property
   If ColIdx < 0 Or ColIdx >= m_lColCount Then Exit Property
   L = val(m_colRow.Item(Row))
   If L = 0 Then Exit Property
   m_RowData(L).data(col) = pData
   m_RecreateIndex = True
   m_isDirty = True
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Let_Data", Error$
End Property

Public Property Get ItemCount() As Long
On Error GoTo ErrHandle

   ItemCount = m_colRow.Count
   
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Get_ItemCount", Error$
End Property
