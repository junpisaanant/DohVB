VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CGridEX"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'-------------------------------------------------------------------------------------------------------------------
'  Programmer : Opas Akkrajun
'  Create Date : 27/09/2002
'  Description : Jenus Grid wrapper
'                        Provide Add,Edit,Delete data in grid
'  Modifly     : akewit thongnoon 23/01/2003
'                       Add cfNumberFloat1Digit
'-------------------------------------------------------------------------------------------------------------------
Public Enum eColFormat
   cfNone = 0
   cfNumeric 'ตัวเลขเฉยๆ เช่น 1023456545689
   cfNumber ' ตัวเลขที่ใส่ ',' ด้วยเช่น 1,000
   cfNumberFloat
   cfNumberFloat1Digit 'Ex  3.3
   cfNumberFloat3Digit 'Ex  3.333
   cfDate
   cfDateTime
   cfUpperCase
End Enum
Private Type TColInfo
   Format As eColFormat
   DefaultWidth As Long
   AllowEdit As Boolean
   isPrompt  As Boolean
End Type

Private WithEvents m_grd As GridEX20.GridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_data As CgrdArray
Private m_del As CgrdArray
Private m_ColInfo()  As TColInfo
Private m_lPromptCount As Long
Private m_lLastPrompt As Long
Private m_lPromptColumn()  As Long
Private m_isOverideRowFormat As Boolean
Private m_isChgRowByKeyReturn As Boolean
Private m_isChgRowByKeyArrow As Boolean
Private m_isAutoSortColumn As Boolean
Private m_isArrangeColumns As Boolean
Private m_isGotFocus As Boolean
Private m_isNotColumnResize As Boolean
Private m_LastRebindIsEmpty As Boolean
Public Event GridUpdate(ColIndex As Long, All As Boolean)
Public Event ValidateEditCol(ByVal RowIndex As Long)

Public Property Get Grid() As GridEX20.GridEX
   Set Grid = m_grd
End Property
Public Property Get GArray() As CgrdArray
   Set GArray = m_data
End Property

Public Property Let NotOverideRowFormat(ByVal pData As Boolean)
     m_isOverideRowFormat = pData
End Property

Public Property Let NotColumnResize(ByVal pData As Boolean)
   m_isNotColumnResize = pData
End Property

Public Property Let AutoSortColumn(ByVal pData As Boolean)
   m_isAutoSortColumn = pData
End Property


Public Property Get AllowColEdit(ByVal Index As Long) As Boolean
On Error GoTo 0
   If Index > 0 And Index <= m_data.ColumnCount Then
      AllowColEdit = m_ColInfo(Index).AllowEdit
   End If
End Property


Public Property Let AllowColEdit(ByVal Index As Long, ByVal b As Boolean)
On Error GoTo 0
   If Index > 0 And Index <= m_data.ColumnCount Then
      m_ColInfo(Index).AllowEdit = b
   End If
End Property



Public Property Let ColumnFormat(ByVal Index As Long, ByVal val As eColFormat)
On Error GoTo 0
   
   m_ColInfo(Index).Format = val
   Select Case val
      Case cfNumeric, cfNumber, cfNumberFloat, cfNumberFloat3Digit, cfNumberFloat1Digit
         If m_grd.Columns.count >= Index Then
            m_grd.Columns(Index).SortType = jgexSortTypeNumeric
         End If
      Case cfDate
         If m_grd.Columns.count >= Index Then
            m_grd.Columns(Index).SortType = jgexSortTypeDate
         End If
      Case cfDateTime
         If m_grd.Columns.count >= Index Then
            m_grd.Columns(Index).SortType = jgexSortTypeDateTime
         End If
      Case Else
         If m_grd.Columns.count >= Index Then
            m_grd.Columns(Index).SortType = jgexSortTypeString
         End If
   End Select
End Property


Public Property Get ColumnFormat(ByVal Index As Long) As eColFormat
On Error GoTo 0
   If Index > 0 And Index <= m_data.ColumnCount Then
      m_ColInfo(Index).Format = m_ColInfo(Index).Format
      ColumnFormat = m_ColInfo(Index).Format
   End If
   
End Property

Public Property Get ColumnCaption(ByVal Index As Long) As String
On Error GoTo 0
   If Index > 0 And Index <= m_grd.Columns.count Then
      ColumnCaption = m_grd.Columns(Index).Caption
   End If
   
End Property

Public Property Get ColumnType(ByVal Index As Long) As jgexColumnTypeConstants
On Error GoTo 0
   If Not (m_grd Is Nothing) Then
      ColumnType = m_grd.Columns.Item(Index).ColumnType
   End If
   
End Property

Public Property Get ColumnCount() As Long
On Error GoTo 0
   If Not (m_grd Is Nothing) Then
      ColumnCount = m_grd.Columns.count
   End If
   
End Property

Public Function Image_Data() As CgrdArray
Dim temp As CgrdArray
Dim data() As String
Dim i As Long, j As Long
Dim cw As Long
   If m_data Is Nothing Then Exit Function
   Set temp = New CgrdArray
   cw = m_data.ColumnCount
   temp.init (cw)
   ReDim data(0 To cw)
   For i = 1 To m_data.ItemCount
      For j = 0 To cw - 1
         data(j) = m_data(i, j)
      Next j
      Call temp.Add(data)
   Next i
   Set Image_Data = temp
End Function


Public Property Get isDirtyData() As Boolean
   If Not m_data Is Nothing Then
      isDirtyData = m_data.isDirty
   End If
End Property

Public Sub InitObject(grd As GridEX20.GridEX, data As CgrdArray, Optional DelList As CgrdArray, Optional ByVal ArrangeColumns As Boolean = True)
On Error GoTo 0
Dim i As Integer
Dim fs As JSFormatStyle
   Set m_grd = grd
   Set m_data = data
   Set m_del = DelList
   m_grd.AllowColumnDrag = False
   ReDim m_ColInfo(1 To m_data.ColumnCount)
   For i = 1 To m_data.ColumnCount
      m_ColInfo(i).Format = cfNone
      If i <= m_grd.Columns.count Then
      
         m_ColInfo(i).DefaultWidth = m_grd.Columns(i).Width
         
      End If
      m_ColInfo(i).AllowEdit = True
   Next i
   
    m_grd.FormatStyles.Clear
    'm_grd.BackColor = RGB(250, 250, 250)
    'm_grd.BackColorBkg = RGB(250, 250, 250)
    Set fs = m_grd.FormatStyles.Add("prompt")
    'fs.BackColor = RGB(255, 255, 255)
     fs.BackColor = &H80000018
    m_isArrangeColumns = ArrangeColumns
    Call Rebind
End Sub


Public Property Get isGotFocus() As Boolean
   isGotFocus = m_isGotFocus
End Property

Public Sub Make_ActionArray(ByVal BeginArray As CgrdArray, ByVal FinalArray As CgrdArray, ByRef ActionArray As CgrdArray, ByVal pPrimaryCol As Long)
Dim i As Long, j As Long
Dim L As Long
Dim cw As Long
Dim data() As String
Dim isUpdate As Boolean

   cw = BeginArray.ColumnCount
   ReDim data(0 To cw)
   
   If ActionArray Is Nothing Then
      Set ActionArray = New CgrdArray
      Call ActionArray.init(cw + 1)
   Else
      ActionArray.Clear
      Call ActionArray.init(cw + 1)
   End If
   
   'Add detelete row(s)
   For i = 1 To BeginArray.ItemCount
      L = FinalArray.FindItem(cw - 1, BeginArray(i, cw - 1))
      If L = 0 Then
         For j = 0 To cw - 1
            data(j) = BeginArray(i, j)
         Next j
         data(cw) = "D"
         Call ActionArray.Add(data)
      End If
   Next i
   
   'Add update row(s)
   For i = 1 To FinalArray.ItemCount
      If Len(FinalArray(i, cw - 1)) > 0 Then
         'Remove delete row
         L = ActionArray.FindItem(cw - 1, FinalArray(i, cw - 1))
         If L > 0 Then
            Call ActionArray.Remove(L)
         End If
         'Add update row
         isUpdate = False
         For j = 0 To cw - 1
            data(j) = FinalArray(i, j)
            If BeginArray(i, j) <> FinalArray(i, j) Then
               isUpdate = True
            End If
         Next j
         data(cw) = "U"
         If isUpdate Then Call ActionArray.Add(data)
      End If
   Next i
      
   'Add Insert row(s)
   For i = 1 To FinalArray.ItemCount
      If Len(FinalArray(i, cw - 1)) = 0 And Len(Trim(FinalArray(i, pPrimaryCol))) > 0 Then
         'Remove update if find duplicate row
         L = ActionArray.FindItem(pPrimaryCol, FinalArray(i, pPrimaryCol))
         If L = 0 Or ActionArray(L, cw) <> "A" Then
            For j = 0 To cw - 2
               data(j) = FinalArray(i, j)
            Next j
            data(cw - 1) = data(pPrimaryCol)
            data(cw) = "A"
            Call ActionArray.Add(data)
         End If
      End If
   Next i
   
End Sub


Public Property Get PromptColumn(ByVal Index As Integer) As Integer
On Error GoTo 0
   If Index > 0 And Index <= m_lPromptCount Then
      PromptColumn = m_lPromptColumn(Index)
   End If
End Property

Public Sub Prompt_Clear()
On Error GoTo 0
Dim i As Long
   Erase m_lPromptColumn
   m_lPromptCount = 0
   For i = 1 To m_grd.Columns.count
      m_grd.Columns(i).Selectable = False
   Next i
   For i = LBound(m_ColInfo) To UBound(m_ColInfo)
      m_ColInfo(i).isPrompt = False
   Next i
   
End Sub

Public Sub Prompt_Add(ByVal pCol As Integer)
On Error GoTo 0
   m_lPromptCount = m_lPromptCount + 1
   ReDim Preserve m_lPromptColumn(1 To m_lPromptCount)
   m_lPromptColumn(m_lPromptCount) = pCol
   m_grd.Columns(pCol).Selectable = True
   m_ColInfo(pCol).isPrompt = True
End Sub

Public Sub PromptForEdit(Optional ByVal pRow As Long = 0, Optional ByVal pCol As Long = 0)
On Error GoTo 0
Dim colCurrent As JSColumn
   
   If Not m_grd.enabled Then Exit Sub
   m_grd.SetFocus
   DoEvents
   If pRow > 0 Then
      m_grd.MoveToRowIndex (pRow)
   End If
   If pCol > 0 Then
      m_grd.COL = pCol
      'enter edit mode
      If m_grd.EditMode <> jgexEditModeOn And m_grd.COL > 0 Then
        m_grd.EditMode = jgexEditModeOn

        'get the current column
        Set colCurrent = m_grd.Columns.ItemByPosition(m_grd.COL)

        'select all the text in the cell
        m_grd.SelStart = 0
        m_grd.SelLength = Len(m_grd.value(colCurrent.Index))
        m_grd.Refresh
      End If
   End If
End Sub

Public Sub Rebind()
On Error GoTo 0
Dim colTemp As JSColumn
Dim w As Long, i As Long
Dim count As Long
Dim ws As Long

   If m_data.ItemCount = 0 And m_LastRebindIsEmpty Then GoTo BEFORE_EXIT
      
   m_grd.ItemCount = m_data.ItemCount
   m_grd.Rebind
   DoEvents
   count = IIf(m_grd.Columns.count > UBound(m_ColInfo), UBound(m_ColInfo), m_grd.Columns.count)

   
   If m_isArrangeColumns Then
      If m_data.ItemCount > 0 Then
         m_grd.ColumnAutoResize = False
         ws = 0
         For Each colTemp In m_grd.Columns
            colTemp.AutoSize
            colTemp.Width = colTemp.Width + 350
            ws = ws + colTemp.Width
         Next
         If ws < m_grd.Width - 400 Then
               m_grd.ColumnAutoResize = True
         End If
      Else
         m_grd.ColumnAutoResize = False
         For i = 1 To count
            If m_grd.Columns(i).Visible Then
               w = w + m_ColInfo(i).DefaultWidth
            End If
         Next i
         If w <= m_grd.Width Then
           m_grd.ColumnAutoResize = True
         Else
            m_grd.ColumnAutoResize = False
            For i = 1 To count
               If m_grd.Columns(i).Visible Then
                  m_grd.Columns(i).Width = m_ColInfo(i).DefaultWidth
               End If
            Next i
         End If
      End If
'   Else
'      For i = 1 To count
'         If m_grd.Columns(i).Visible Then
'            W = W + m_ColInfo(i).DefaultWidth
'         End If
'      Next i
'
'      If W <= m_grd.Width Then
'
'        m_grd.ColumnAutoResize = m_isArrangeColumns
'
'      Else
'         m_grd.ColumnAutoResize = False
'         For i = 1 To count
'            If m_grd.Columns(i).Visible Then
'               m_grd.Columns(i).Width = m_ColInfo(i).DefaultWidth
'            End If
'         Next i
'      End If
      
   End If
   If Not (m_del Is Nothing) Then
      m_del.Clear
   End If
   m_data.isDirty = False
   
   If m_grd.ItemCount = 0 Then
      m_LastRebindIsEmpty = True
   Else
      m_LastRebindIsEmpty = False
   End If
BEFORE_EXIT:
   RaiseEvent GridUpdate(0, True)
End Sub
Public Sub DataClear()
On Error GoTo 0
   m_data.Clear
   m_grd.ItemCount = 0
   m_grd.Rebind
   If Not (m_del Is Nothing) Then
      m_del.Clear
   End If
End Sub
Public Sub Refetch(Optional ByVal HoldSortSetting As Boolean = True)
On Error GoTo 0
   Call m_grd.Refetch(HoldSortSetting)
   DoEvents
End Sub

Public Sub RefreshEditCol(ByVal RowPosition As Long)
On Error GoTo 0
Dim i As Long
Dim lRow As Long
Dim RowBuffer As JSRowData

   If RowPosition <= 0 Then Exit Sub
   lRow = m_grd.RowIndex(RowPosition)
   RaiseEvent ValidateEditCol(lRow)
   DoEvents
   Set RowBuffer = m_grd.GetRowData(RowPosition)
   If Not (RowBuffer Is Nothing) Then
      For i = 1 To m_grd.Columns.count
         If m_ColInfo(i).AllowEdit And m_ColInfo(i).isPrompt Then
            RowBuffer.CellStyle(i) = "prompt"
         Else
            RowBuffer.CellStyle(i) = ""
         End If
      Next i
   End If

End Sub


Public Sub RefreshRowIndex(ByVal RowIndex As Long)
On Error GoTo 0
   Call m_grd.RefreshRowIndex(RowIndex)
End Sub


Private Sub Class_Initialize()
On Error GoTo 0
   m_lLastPrompt = 0
   m_lPromptCount = 0
   m_isAutoSortColumn = True
End Sub

Private Sub Class_Terminate()
On Error Resume Next
   Erase m_lPromptColumn
   Erase m_ColInfo
   Set m_grd = Nothing
End Sub

Private Sub m_grd_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo 0
   If Not m_ColInfo(ColIndex).AllowEdit Then
      Cancel = True
   End If
End Sub

Private Sub m_grd_Change()
   'RaiseEvent GridUpdate(m_grd.col, False)
End Sub

Private Sub m_grd_ColResize(ByVal ColIndex As Integer, ByVal NewColWidth As Long, ByVal Cancel As GridEX20.JSRetBoolean)
 On Error Resume Next
 If m_isNotColumnResize Then
    m_grd.ColumnAutoResize = False
 Else
    m_grd.ColumnAutoResize = m_isArrangeColumns
 End If
End Sub

'Private Sub m_grd_ColumnHeaderClick(ByVal Column As GridEX20.JSColumn)
'On Error Resume Next
'   Screen.ActiveForm.Enabled = False
'   Screen.MousePointer = vbHourglass
'   DoEvents
'
'   If Not m_isAutoSortColumn Then Screen.MousePointer = vbDefault: Screen.ActiveForm.Enabled = True: Exit Sub
'   If m_grd.ItemCount > 10000 Then Exit Sub 'Disable sort very large data
'   If m_grd.SortKeys.count > 0 Then
'      If m_grd.SortKeys.Item(1).SortOrder = jgexSortAscending Then
'         m_grd.SortKeys.Clear
'         Call m_grd.SortKeys.Add(Column.Index, jgexSortDescending)
'      Else
'         m_grd.SortKeys.Clear
'         Call m_grd.SortKeys.Add(Column.Index, jgexSortAscending)
'      End If
'   Else
'      Call m_grd.SortKeys.Add(Column.Index, jgexSortDescending)
'   End If
'
'   DoEvents
'   Screen.MousePointer = vbDefault
'   Screen.ActiveForm.Enabled = True
'
'End Sub


Private Sub m_grd_GotFocus()
On Error Resume Next
   m_isGotFocus = True
   If m_lPromptCount > 0 And (m_grd.AllowEdit Or m_grd.AllowAddNew Or m_grd.AllowDelete) And m_data.ItemCount > 0 Then
      Screen.ActiveForm.enabled = True
      If m_lLastPrompt > 0 Then
         Call PromptForEdit(, m_lLastPrompt)
      Else
         Call PromptForEdit(, m_lPromptColumn(1))
      End If
   End If
End Sub


Private Sub m_grd_KeyDown(KeyCode As Integer, Shift As Integer)
Dim L As Long
Dim lCol As Long
Dim lRow As Long
   If m_grd.row = 0 Then Exit Sub
   
   If m_lPromptCount > 0 Then
      lCol = m_grd.COL
      lRow = m_grd.RowIndex(m_grd.row)
         
      Select Case KeyCode
         Case vbKeyReturn
            If lCol = m_lPromptColumn(m_lPromptCount) Then
               m_isChgRowByKeyReturn = True
            Else
               KeyCode = 0
               For L = 1 To m_lPromptCount - 1
                  If lCol = m_lPromptColumn(L) Then
                     m_grd.COL = m_lPromptColumn(L + 1)
                     Exit For
                  End If
               Next L
            End If
            
'         Case vbKeyTab
'           'm_isChgRowByKeyReturn = True
         Case vbKeyUp, vbKeyDown ', vbKeyLeft ', vbKeyRight
            m_isChgRowByKeyArrow = True
            m_lLastPrompt = m_grd.COL
      End Select
   End If
End Sub

Private Sub m_grd_KeyPress(KeyAscii As Integer)
On Error GoTo 0
   If m_grd.row = 0 Or m_grd.COL = 0 Then Exit Sub
   If KeyAscii >= 32 Then
      Select Case m_ColInfo(m_grd.COL).Format
         Case cfDate, cfDateTime
            If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> Asc("/") And (KeyAscii <> vbKeyBack) Then
               KeyAscii = 0
            End If
            
         Case cfNumber
            If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And (KeyAscii <> vbKeyBack) And (KeyAscii <> Asc("-")) Then
               KeyAscii = 0
            End If
      
         Case cfNumberFloat, cfNumberFloat3Digit, cfNumberFloat1Digit
            If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> Asc(".") And (KeyAscii <> vbKeyBack) And (KeyAscii <> Asc("-")) Then
               KeyAscii = 0
            End If
            
         Case cfNumeric
            If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And (KeyAscii <> vbKeyBack) Then
               KeyAscii = 0
            End If
            
         Case cfUpperCase
            KeyAscii = Asc(UCase(Chr(KeyAscii)))
      End Select
   End If
End Sub


Private Sub m_grd_LostFocus()
On Error Resume Next
   m_isGotFocus = False
   If m_lPromptCount > 0 Then
      Screen.ActiveForm.enabled = True
      'm_lLastPrompt = m_lPromptColumn(1)
   End If
End Sub

Private Sub m_grd_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
Dim colCurrent As JSColumn
   
   'if GridEX isn't in edit mode and there is a current column
   If (m_isChgRowByKeyReturn And m_lPromptCount > 0) Then
      m_grd.EditMode = jgexEditModeOn
      m_isChgRowByKeyReturn = False
      m_grd.COL = m_lPromptColumn(1)
   ElseIf (m_isChgRowByKeyArrow And m_lPromptCount > 0) Then
      m_grd.EditMode = jgexEditModeOn
      m_isChgRowByKeyArrow = False
      m_grd.COL = IIf(m_lLastPrompt > 0, m_lLastPrompt, m_lPromptColumn(1))
   End If
   If m_grd.COL > 0 Then
      If (m_grd.Columns(m_grd.COL).EditType = jgexEditModeOn And m_grd.COL <> 0) Then
         'enter edit mode
         m_grd.EditMode = jgexEditModeOn
         'get the current column
         Set colCurrent = m_grd.Columns.ItemByPosition(m_grd.COL)
         'select all the text in the cell
         m_grd.SelStart = 0
         m_grd.SelLength = Len(m_grd.value(colCurrent.Index))
      End If
   End If
   m_lLastPrompt = m_grd.COL
End Sub

Private Sub m_grd_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo 0
Dim i As Long
   If RowBuffer.RowIndex <= 0 Then Exit Sub
   If Not m_isOverideRowFormat Then
      If m_grd.AllowEdit Then
         For i = 1 To m_lPromptCount
            If m_ColInfo(i).AllowEdit Then
               RowBuffer.CellStyle(m_lPromptColumn(i)) = "prompt"
            End If
         Next i
      End If
   Else
       m_isOverideRowFormat = False
   End If
End Sub

Private Sub m_Grd_UnboundAddNew(ByVal NewRowBookmark As GridEX20.JSRetVariant, ByVal Values As GridEX20.JSRowData)
Dim s() As String
Dim L As Long
   ReDim s(0 To m_grd.Columns.count - 1)
   For L = 1 To m_grd.Columns.count
      Select Case m_ColInfo(L).Format
         Case cfNumber, cfNumberFloat, cfNumberFloat1Digit, cfNumberFloat3Digit
            s(L - 1) = Replace(Values(L), ",", "")
         Case Else
            s(L - 1) = Values(L)
      End Select
   Next L
   Call m_data.Add(s)
End Sub

Private Sub m_Grd_UnboundDelete(ByVal RowIndex As Long, ByVal Bookmark As Variant)
On Error GoTo 0
   Call m_data.Remove(RowIndex)
   RaiseEvent ValidateEditCol(RowIndex)
End Sub

Private Sub m_Grd_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
On Error GoTo 0
Dim L As Long
Dim d As Double
   If RowIndex <= 0 Then Exit Sub
   RaiseEvent ValidateEditCol(RowIndex)
   For L = 1 To m_grd.Columns.count

      Select Case m_ColInfo(L).Format
         Case cfNumber
            Values(L) = Format(m_data(RowIndex, L - 1), "#,##0")
         Case cfNumberFloat
            d = val(m_data(RowIndex, L - 1)) * 100
            d = d / 100
            Values(L) = Format(d, "#,##0.00")
         Case cfNumberFloat1Digit
            d = val(m_data(RowIndex, L - 1)) * 10
            d = d / 10
            Values(L) = Format(d, "#,##0.0")
         Case cfNumberFloat3Digit
            d = val(m_data(RowIndex, L - 1)) * 1000
            d = Fix(d) / 1000
            Values(L) = Format(d, "#,##0.000")
         Case cfDate
            Values(L) = BCDate(UserDate(m_data(RowIndex, L - 1), True))
         Case Else
            Values(L) = m_data(RowIndex, L - 1)
      End Select
   Next L
End Sub

Private Sub m_Grd_UnboundUpdate(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
On Error GoTo 0
Dim L As Long
   For L = 1 To m_grd.Columns.count
      Select Case m_ColInfo(L).Format
         Case cfNumber, cfNumberFloat, cfNumberFloat1Digit, cfNumberFloat3Digit
            m_data(RowIndex, L - 1) = Replace(Values(L), ",", "")
         Case Else
            m_data(RowIndex, L - 1) = Values(L)
      End Select
   Next L
End Sub



Private Sub m_grd_Validate(Cancel As Boolean)
   m_grd.Update
End Sub


Public Sub MoveFirst()
On Error Resume Next
   m_isChgRowByKeyArrow = True
   m_grd.MoveFirst
   If m_lPromptCount > 0 And (m_grd.AllowEdit Or m_grd.AllowAddNew Or m_grd.AllowDelete) And m_data.ItemCount > 0 Then
      Call PromptForEdit(, m_lLastPrompt)
   End If
   
End Sub


Public Sub MoveLast()
On Error Resume Next
   m_isChgRowByKeyArrow = True
   m_grd.MoveLast
   If m_lPromptCount > 0 And (m_grd.AllowEdit Or m_grd.AllowAddNew Or m_grd.AllowDelete) And m_data.ItemCount > 0 Then
      Call PromptForEdit(, m_lLastPrompt)
   End If
End Sub

