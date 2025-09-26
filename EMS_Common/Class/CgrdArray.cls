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
'  Programmer : Opas Akkrajun
'  Create Date : 10/09/2002
'  Description : Data storage array provide (Insert,Remove).
'                        Don't worry about redim array
' Modifly By : Akewit
' Date Modifly : 1/9/2003
'-------------------------------------------------------------------------------------------------------------------


Private Const MODULE_NAME = "CgrdArray"
Private Const CHUNK_PRIMARY = 1024
Private Const CHUNK_EXTEN = 256
Private Type TRowData
   data As Variant
End Type

Private m_SearchIndex As Collection
Private m_RowData() As TRowData
Private m_colRow As Collection
Private m_colRowGarbage As Collection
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


Public Function AddEx(ParamArray data())
Dim L As Long, lCol As Long
Dim tdata() As String
   ReDim tdata(0 To m_lColCount - 1)
   lCol = IIf(UBound(data) >= m_lColCount, m_lColCount - 1, UBound(data))
   For L = 0 To lCol
      tdata(L) = data(L)
   Next L
   AddEx = Add(tdata)
End Function

Public Function FindItem(ByVal pcol As Long, ByVal pData As String, Optional ByVal pStartRow = 1) As Long
On Error GoTo ErrHandle
'Return first row to find
'return 0 on fail
Dim lcount As Long
Dim L As Long
Dim s As String
   FindItem = 0
   
   lcount = Me.ItemCount
   If lcount = 0 Or pStartRow > lcount Or pcol >= Me.ColumnCount Then Exit Function
   If pcol = m_lIndexCol Then
      If m_RecreateIndex Then MakeIndex
      On Error Resume Next
      s = m_SearchIndex.Item("#KEY#" & pData)
      FindItem = val(s)
   Else
      For L = pStartRow To lcount
         If data(L, pcol) = pData Then
            FindItem = L
            Exit For
         End If
      Next L
   End If
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "FindItem", error$
End Function


Public Function FindPattern(ByVal pcol As Long, ByVal pData As String, Optional ByVal pStartRow = 1, Optional ByVal blnSensitive As Boolean = True) As Long
On Error GoTo ErrHandle
'Return first row to find
'return 0 on fail
Dim lcount As Long
Dim L As Long
Dim s As String
Dim strlen As Long
   FindPattern = 0
   
   lcount = Me.ItemCount
   If lcount = 0 Or pStartRow > lcount Or pcol >= Me.ColumnCount Then Exit Function
   strlen = Len(pData)
   For L = pStartRow To lcount
    If Not blnSensitive Then
         If UCase(Left(data(L, pcol), strlen)) = UCase(pData) Then
            FindPattern = L
            Exit For
         End If
    Else
         If Left(data(L, pcol), strlen) = pData Then
            FindPattern = L
            Exit For
         End If
    End If
   Next L
   
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "FindPattern", error$
End Function

Public Function FindPatternBackWard(ByVal pcol As Long, ByVal pData As String, Optional ByVal pStartRow = 1, Optional ByVal blnSensitive As Boolean = True) As Long
On Error GoTo ErrHandle
'Return first row to find
'return 0 on fail
Dim lcount As Long
Dim L As Long
Dim s As String
Dim strlen As Long
Dim Rowcount As Long
   FindPatternBackWard = 0
   
   lcount = Me.ItemCount
   'If pStartRow = 1 Then pStartRow = lcount
   If lcount = 0 Or pStartRow > lcount Or pcol >= Me.ColumnCount Then Exit Function
   strlen = Len(pData)
   If pStartRow = lcount Then Rowcount = lcount Else Rowcount = pStartRow
   For L = Rowcount To 1 Step -1
    If Not blnSensitive Then
    
      If UCase(Left(data(L, pcol), strlen)) = UCase(pData) Then
         FindPatternBackWard = L
         Exit For
      End If
      
    Else
    
      If Left(data(L, pcol), strlen) = pData Then
         FindPatternBackWard = L
         Exit For
      End If
      
    End If
   Next L
   
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "FindPatternBackWard", error$
End Function


Public Property Get ColumnCount() As Long
On Error GoTo ErrHandle
      
   ColumnCount = m_lColCount
      
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Get_ColumnCount", error$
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
   For i = m_SearchIndex.count To 1 Step -1
      Call m_SearchIndex.Remove(i)
   Next i
   For i = 1 To Me.ItemCount
      s = Me.data(i, m_lIndexCol)
      Call m_SearchIndex.Add(i, "#KEY#" & s)
   Next i
End Sub


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   m_lArraySize = CHUNK_PRIMARY
   Set m_SearchIndex = New Collection
   Set m_colRow = New Collection
   Set m_colRowGarbage = New Collection
   Call Clear
   
   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Class_Initialize", error$
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Erase m_RowData
   Set m_SearchIndex = Nothing
   Set m_colRow = Nothing
   Set m_colRowGarbage = Nothing
   
   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Class_Terminate", error$
End Sub

Public Sub Init(ByVal colCount As Long, Optional ByVal pIndexColumn = -1)
On Error GoTo ErrHandle
   m_lColCount = colCount
   m_lIndexCol = pIndexColumn
   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Init", error$
End Sub

Public Sub Clear()
On Error GoTo ErrHandle
Dim i As Long
   Do While m_colRow.count > 0
      Call m_colRow.Remove(m_colRow.count)
   Loop
   Do While m_colRowGarbage.count > 0
      Call m_colRowGarbage.Remove(m_colRowGarbage.count)
   Loop
   For i = 1 To m_lArraySize
      m_colRowGarbage.Add CStr(i), "KEY" & i
   Next i
   m_RecreateIndex = True
   m_isDirty = False
   ReDim m_RowData(1 To m_lArraySize)
   
   Exit Sub
ErrHandle:
   Err.Raise Err.Number, "Clear", error$
End Sub

Public Function Add(pData As Variant) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim row As Long

   Add = False
   If m_colRowGarbage.count = 0 Then
      For i = m_lArraySize + 1 To m_lArraySize + CHUNK_EXTEN
         m_colRowGarbage.Add CStr(i), "KEY" & i
      Next i
      m_lArraySize = m_lArraySize + CHUNK_EXTEN
      ReDim Preserve m_RowData(1 To m_lArraySize)
   End If
   On Error Resume Next
   row = val(m_colRowGarbage.Item(1))
   If row = 0 Then Exit Function
   ReDim m_RowData(row).data(0 To m_lColCount - 1)
   For i = 0 To m_lColCount - 1
      m_RowData(row).data(i) = pData(i)
   Next i

   m_colRowGarbage.Remove (1)
   m_colRow.Add CStr(row), "KEY" & row
   m_RecreateIndex = True
   m_isDirty = True
   Add = True
   
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "Add", error$
End Function

Public Function Remove(ByVal row As Long) As Boolean
On Error GoTo ErrHandle
Dim s As String
Dim L As Long
   Remove = False
   On Error Resume Next
   s = m_colRow.Item(row)
   If val(s) = 0 Then Exit Function
   m_colRow.Remove (row)
   m_colRowGarbage.Add s, "KEY" & s
   m_RecreateIndex = True
   m_isDirty = True
   Remove = True
   
   Exit Function
ErrHandle:
   Err.Raise Err.Number, "Remove", error$
End Function

Public Property Get RowData(ByVal row As Variant) As Variant()
On Error GoTo ErrHandle
Dim Idx As Long
Dim L As Long
   
   If row <= 0 Or row > m_colRow.count Then Exit Property
   L = m_colRow.Item(row)
   If L = 0 Then Exit Property
   RowData = m_RowData(L).data
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Get_ColumnPipe", error$
End Property

Public Property Get ColumnData(ByVal COL As Variant) As Variant()
On Error GoTo ErrHandle
Dim row As Long
Dim L As Long
Dim D As Variant
ReDim TmpCol(0 To m_colRow.count) As Variant

   If COL < 0 Or COL > m_lColCount Then Exit Property
   For row = 1 To m_colRow.count
      L = val(m_colRow.Item(row))
      If L = 0 Then Exit Property
      TmpCol(row - 1) = m_RowData(L).data(COL)
   Next row
   
   ColumnData = TmpCol

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Get_ColumnPipe", error$
End Property

Public Property Get data(ByVal row As Long, ByVal COL As Variant) As String
Attribute data.VB_UserMemId = 0
On Error GoTo ErrHandle
Dim L As Long
Dim ColIdx As Long
Dim s As String

   If row <= 0 Or row > m_colRow.count Then Exit Property
   If ColIdx < 0 Or ColIdx >= m_lColCount Then Exit Property
   L = val(m_colRow.Item(row))
   If L = 0 Then Exit Property
   data = m_RowData(L).data(COL)
   
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Get_Data", error$
End Property

Public Property Let data(ByVal row As Long, ByVal COL As Variant, ByVal pData As String)
On Error GoTo ErrHandle
Dim L As Long
Dim ColIdx As Long
Dim s As String
   If row <= 0 Or row > m_colRow.count Then Exit Property
   If ColIdx < 0 Or ColIdx >= m_lColCount Then Exit Property
   L = val(m_colRow.Item(row))
   If L = 0 Then Exit Property
   m_RowData(L).data(COL) = pData
   m_RecreateIndex = True
   m_isDirty = True
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Let_Data", error$
End Property

Public Property Get ItemCount() As Long
On Error GoTo ErrHandle

   ItemCount = m_colRow.count
   
   Exit Property
ErrHandle:
   Err.Raise Err.Number, "Property_Get_ItemCount", error$
End Property

Public Sub MoveRow(ByVal DesRow As Long, ByVal SrcRow As Long)
On Error GoTo ErrHandle
Dim idx1 As Long, idx2 As Long, Direction As Long
Dim i As Long
Dim tmp As Variant
   If DesRow <= 0 Or DesRow > m_colRow.count Then Exit Sub
   If SrcRow <= 0 Or SrcRow > m_colRow.count Then Exit Sub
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
   Err.Raise Err.Number, "Property_Get_Data", error$
End Sub


