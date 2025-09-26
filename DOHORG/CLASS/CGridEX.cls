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
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit
'-------------------------------------------------------------------------------------------------------------------
'  Programmer : Opas Akkrajun
'  Create Date : 31/01/2004
'  Description : Modify from CGridEX
'-------------------------------------------------------------------------------------------------------------------

Private Type TColInfo
   Format As eColFormat
   DefaultWidth As Long
   isPrompt  As Boolean 'Promt for exit
   isAlwayEdit As Boolean 'Ignore value that return from event ValidateEditCol
End Type

Private WithEvents m_grd As GridEX20.GridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_Data As CgrdArray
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
Private m_ActFlag As Long '0=NOP 1=Update
Private m_ActRow As Long, m_ActRowIdx As Long
Private m_ActColIdx As Long
Private m_pos As jgexHitTestConstants
Private m_isThaiDate As Boolean
'Color property
Private m_lEmptyDataColor As Long
Private m_lDisableCellColor As Long
Private m_lPromptEditColor As Long

'Flag
Private m_isRebinding As Boolean

Public Event ValidateEditCol(ByVal RowIndex As Long, ByRef isEdit As Boolean)
Public Event ColUpdate(ByVal RowIndex As Long, ByVal ColIndex As Long)
Public Event RowDbClick(ByVal RowIndex As Long)



'Internal Use function
'
Private Function Date_Validate(ByVal pYear As Long, ByVal pMonth As Long, ByVal pDay) As Boolean
Dim d As Date
   Date_Validate = False
   d = DateSerial(pYear, pMonth, pDay)
   If year(d) <> pYear Or month(d) <> pMonth Or day(d) <> pDay Then Exit Function
   Date_Validate = True
End Function


Private Function DateDMY2YMD(ByVal pDMY As String _
                           , Optional ByVal isThai As Boolean = False _
                           , Optional ByVal DayDelimeter1 As String = "-" _
                           , Optional ByVal isClearOnInvlid As Boolean = True) As String
On Error GoTo 0
Dim s As String
Dim Data() As String

   pDMY = Trim$(pDMY)
   
   DateDMY2YMD = IIf(isClearOnInvlid, "", pDMY)
   
   Data = Split(Left(pDMY, 10), "-")
   If UBound(Data) < 2 Then
      Data = Split(Left(pDMY, 10), "/")
   End If
   If UBound(Data) < 2 Then Exit Function
   If Not Date_Validate(val(Data(2)), val(Data(1)), val(Data(0))) Then Exit Function
   If isThai Then
      s = Format(val(Data(2)) + 543, "0000") & DayDelimeter1 & Format(Data(1), "00") & DayDelimeter1 & Format(Data(0), "00")
   Else
      s = Format(Data(2), "0000") & DayDelimeter1 & Format(Data(1), "00") & DayDelimeter1 & Format(Data(0), "00")
   End If
   s = s & Mid(pDMY, 11)
   DateDMY2YMD = s
End Function


Private Function DateYMD2DMY(ByVal pYMD As String _
                           , Optional ByVal isThai As Boolean = False _
                           , Optional ByVal DayDelimeter1 As String = "/" _
                           , Optional ByVal isClearOnInvlid As Boolean = True) As String
On Error GoTo 0
Dim s As String
Dim Data() As String

   pYMD = Trim$(pYMD)
   
   DateYMD2DMY = IIf(isClearOnInvlid, "", pYMD)
      
   Data = Split(Left(pYMD, 10), "-")
  If UBound(Data) < 2 Then
      Data = Split(Left(pYMD, 10), "/")
   End If
   If UBound(Data) < 2 Then Exit Function
   If Not Date_Validate(val(Data(0)), val(Data(1)), val(Data(2))) Then Exit Function
   If isThai Then
      s = Format(Data(2), "00") & DayDelimeter1 & Format(Data(1), "00") & DayDelimeter1 & Format(val(Data(0)) + 543, "0000")
   Else
      s = Format(Data(2), "00") & DayDelimeter1 & Format(Data(1), "00") & DayDelimeter1 & Format(Data(0), "0000")
   End If
   s = s & Mid(pYMD, 11)
   DateYMD2DMY = s
End Function


Public Property Let ColumnFormat(ByVal Index As Long, ByVal val As eColFormat)
On Error GoTo 0
   
   m_ColInfo(Index).Format = val
   Select Case val
      Case cfInteger, cfFloat, cfFormatInteger, cfFormatFloat
         If m_grd.Columns.Count >= Index Then
            m_grd.Columns(Index).SortType = jgexSortTypeNumeric
         End If
      Case cfDate
         If m_grd.Columns.Count >= Index Then
            m_grd.Columns(Index).SortType = jgexSortTypeDate
         End If
      Case cfDateTime
         If m_grd.Columns.Count >= Index Then
            m_grd.Columns(Index).SortType = jgexSortTypeDateTime
         End If
      Case Else
         If m_grd.Columns.Count >= Index Then
            m_grd.Columns(Index).SortType = jgexSortTypeString
         End If
   End Select
End Property


Public Property Get ColumnFormat(ByVal Index As Long) As eColFormat
On Error GoTo 0
   If Index > 0 And Index <= m_Data.ColumnCount Then
      m_ColInfo(Index).Format = m_ColInfo(Index).Format
   End If
   
End Property


Public Property Get ColumnCount() As Long
On Error GoTo 0
   If Not (m_grd Is Nothing) Then
      ColumnCount = m_grd.Columns.Count
   End If
   
End Property

Public Property Get EmptyDataColor() As Long
   EmptyDataColor = m_lEmptyDataColor
End Property

Public Property Let EmptyDataColor(ByVal color As Long)
   m_lEmptyDataColor = color
   If Not (m_grd Is Nothing) Then
      m_grd.BackColor = m_lEmptyDataColor
      m_grd.BackColorBkg = m_lEmptyDataColor
   End If
End Property

Public Property Get DisableCellColor() As Long
   DisableCellColor = m_lDisableCellColor
End Property

Public Property Let DisableCellColor(ByVal color As Long)
   m_lDisableCellColor = color
   If Not (m_grd Is Nothing) Then
      
   End If
End Property

Public Property Get isThaiDate() As Boolean
   isThaiDate = m_isThaiDate
End Property

Public Property Let isThaiDate(ByVal B As Boolean)
   m_isThaiDate = B
End Property


Public Property Get PromptEditColor() As Long
   PromptEditColor = m_lPromptEditColor
End Property

Public Property Let PromptEditColor(ByVal color As Long)
Dim i As Long
Dim fs As JSFormatStyle

   m_lPromptEditColor = color
   If Not (m_grd Is Nothing) Then
      For i = 1 To m_grd.FormatStyles.Count
         If m_grd.FormatStyles.Item(i).Name = "prompt" Then
            m_grd.FormatStyles.Remove (i)
            Set fs = m_grd.FormatStyles.Add("prompt")
            fs.BackColor = m_lPromptEditColor
         End If
         Exit For
      Next i
   End If
End Property

Public Property Get GridSort() As Boolean
   GridSort = m_isAutoSortColumn
End Property


Public Property Let GridSort(ByVal Value As Boolean)
   m_isAutoSortColumn = Value
End Property


Public Function CloneArray() As CgrdArray
Dim Temp As CgrdArray
Dim Data() As String
Dim i As Long, j As Long
Dim cw As Long
   If m_Data Is Nothing Then Exit Function
   Set Temp = New CgrdArray
   cw = m_Data.ColumnCount
   Temp.Init (cw)
   ReDim Data(0 To cw)
   For i = 1 To m_Data.ItemCount
      For j = 0 To cw - 1
         Data(j) = m_Data(i, j)
      Next j
      Call Temp.Add(Data)
   Next i
   Set CloneArray = Temp
End Function


Public Property Get isDirtyData() As Boolean
   If Not m_Data Is Nothing Then
      isDirtyData = m_Data.isDirty
   End If
End Property

Public Sub InitObject(grd As GridEX20.GridEX, Data As CgrdArray, Optional DelList As CgrdArray, Optional ByVal ArrangeColumns As Boolean = True)
On Error GoTo 0
Dim i As Integer
Dim fs As JSFormatStyle
   Set m_grd = grd
   Set m_Data = Data
   Set m_del = DelList
   ReDim m_ColInfo(1 To m_Data.ColumnCount)
   For i = 1 To m_Data.ColumnCount
      m_ColInfo(i).Format = cfnone
      If i <= m_grd.Columns.Count Then
         m_ColInfo(i).DefaultWidth = m_grd.Columns(i).Width
      End If
   Next i
   
   'Init Grid property
   m_grd.FormatStyles.Clear
   m_grd.BackColor = m_lEmptyDataColor
   m_grd.BackColorBkg = m_lEmptyDataColor
   Set fs = m_grd.FormatStyles.Add("prompt")
   fs.BackColor = m_lPromptEditColor
   
   m_isArrangeColumns = ArrangeColumns
End Sub


Public Property Get isGotFocus() As Boolean
   isGotFocus = m_isGotFocus
End Property

Public Sub Make_ActionArray(ByVal BeginArray As CgrdArray, ByVal FinalArray As CgrdArray, ByRef ActionArray As CgrdArray, ByVal pPrimaryCol As Long)
Dim i As Long, j As Long
Dim L As Long
Dim cw As Long
Dim Data() As String
Dim isUpdate As Boolean

   cw = BeginArray.ColumnCount
   ReDim Data(0 To cw)
   
   If ActionArray Is Nothing Then
      Set ActionArray = New CgrdArray
      Call ActionArray.Init(cw + 1)
   Else
      ActionArray.Clear
      Call ActionArray.Init(cw + 1)
   End If
   
   'Add detelete row(s)
   For i = 1 To BeginArray.ItemCount
      L = FinalArray.FindItem(cw - 1, BeginArray(i, cw - 1))
      If L = 0 Then
         For j = 0 To cw - 1
            Data(j) = BeginArray(i, j)
         Next j
         Data(cw) = "D"
         Call ActionArray.Add(Data)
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
            Data(j) = FinalArray(i, j)
            If BeginArray(i, j) <> FinalArray(i, j) Then
               isUpdate = True
            End If
         Next j
         Data(cw) = "U"
         If isUpdate Then Call ActionArray.Add(Data)
      End If
   Next i
      
   'Add Insert row(s)
   For i = 1 To FinalArray.ItemCount
      If Len(FinalArray(i, cw - 1)) = 0 And Len(Trim(FinalArray(i, pPrimaryCol))) > 0 Then
         'Remove update if find duplicate row
         L = ActionArray.FindItem(pPrimaryCol, FinalArray(i, pPrimaryCol))
         If L = 0 Or ActionArray(L, cw) <> "A" Then
            For j = 0 To cw - 2
               Data(j) = FinalArray(i, j)
            Next j
            Data(cw - 1) = Data(pPrimaryCol)
            Data(cw) = "A"
            Call ActionArray.Add(Data)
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
   For i = 1 To m_grd.Columns.Count
      m_grd.Columns(i).Selectable = False
   Next i
   For i = LBound(m_ColInfo) To UBound(m_ColInfo)
      m_ColInfo(i).isPrompt = False
      m_ColInfo(i).isAlwayEdit = False
   Next i
   
End Sub

Public Sub Prompt_Add(ByVal pcol As Integer, Optional ByVal AlwayEdit As Boolean = False)
On Error GoTo 0
   m_lPromptCount = m_lPromptCount + 1
   ReDim Preserve m_lPromptColumn(1 To m_lPromptCount)
   m_lPromptColumn(m_lPromptCount) = pcol
   m_grd.Columns(pcol).Selectable = True
   m_ColInfo(pcol).isPrompt = True
   m_ColInfo(pcol).isAlwayEdit = AlwayEdit
End Sub

Public Sub PromptForEdit(Optional ByVal pRow As Long = 0, Optional ByVal pcol As Long = 0)
On Error GoTo 0
Dim colCurrent As JSColumn

   If m_isGotFocus Then Exit Sub
   If Not m_grd.Enabled Then Exit Sub

   If Not (Screen.ActiveControl Is m_grd) Then
      m_grd.SetFocus
   End If
   DoEvents
   If pRow > 0 Then
      m_grd.MoveToRowIndex (pRow)
   End If
   If pcol > 0 Then
      m_grd.col = pcol
      'enter edit mode
      If m_grd.EditMode <> jgexEditModeOn And m_grd.col > 0 Then
        m_grd.EditMode = jgexEditModeOn

        'get the current column
        Set colCurrent = m_grd.Columns.ItemByPosition(m_grd.col)

        'select all the text in the cell
        m_grd.SelStart = 0
        m_grd.SelLength = Len(m_grd.Value(colCurrent.Index))
        m_grd.Refresh
      End If
   End If
End Sub

Public Sub Rebind()
On Error GoTo ERR_HANDLE
Dim colTemp As JSColumn
Dim W As Long, i As Long
Dim Count As Long
Dim ws As Long
   m_isRebinding = True
   m_grd.ItemCount = m_Data.ItemCount
   m_grd.Rebind
   'DoEvents
   Count = IIf(m_grd.Columns.Count > UBound(m_ColInfo), UBound(m_ColInfo), m_grd.Columns.Count)
   If m_isArrangeColumns Then
      If m_Data.ItemCount > 0 Then
         m_grd.ColumnAutoResize = False
         ws = 0
         For Each colTemp In m_grd.Columns
            If colTemp.Visible Then
               colTemp.AutoSize
               colTemp.Width = colTemp.Width + 350
               ws = ws + colTemp.Width
            End If
         Next
         If ws < m_grd.Width - 400 Then
            m_grd.ColumnAutoResize = True
         End If
      Else
         m_grd.ColumnAutoResize = False
         For i = 1 To Count
            If m_grd.Columns(i).Visible Then
               W = W + m_ColInfo(i).DefaultWidth
            End If
         Next i
         If W <= m_grd.Width Then
            m_grd.ColumnAutoResize = True
         Else
            m_grd.ColumnAutoResize = False
            For i = 1 To Count
               If m_grd.Columns(i).Visible Then
                  m_grd.Columns(i).Width = m_ColInfo(i).DefaultWidth
               End If
            Next i
         End If
      End If
   Else
      For i = 1 To Count
         If m_grd.Columns(i).Visible Then
            W = W + m_ColInfo(i).DefaultWidth
         End If
      Next i
      
      If W <= m_grd.Width Then
         m_grd.ColumnAutoResize = True
      Else
         m_grd.ColumnAutoResize = False
         For i = 1 To Count
            If m_grd.Columns(i).Visible Then
               m_grd.Columns(i).Width = m_ColInfo(i).DefaultWidth
            End If
         Next i
      End If
      
   End If
   If Not (m_del Is Nothing) Then
      m_del.Clear
   End If
   m_Data.isDirty = False
   m_isRebinding = False
Exit Sub
ERR_HANDLE:
   m_isRebinding = False
End Sub
Public Sub DataClear()
On Error GoTo 0
   m_Data.Clear
   m_grd.ItemCount = 0
   m_grd.Rebind
   If Not (m_del Is Nothing) Then
      m_del.Clear
   End If
End Sub
Public Sub Refetch(Optional ByVal HoldSortSetting As Boolean = True)
On Error GoTo 0
   
   m_grd.Refetch HoldSortSetting
   DoEvents
End Sub


Public Sub Refresh()
On Error GoTo 0
   
   Call m_grd.Refresh
   DoEvents
End Sub


Public Sub RefreshEditCol(ByVal RowPosition As Long)
On Error GoTo 0
Dim i As Long
Dim lrow As Long
Dim RowBuffer As JSRowData
Dim isEdit As Boolean

   If RowPosition <= 0 Then Exit Sub
   lrow = m_grd.RowIndex(RowPosition)
   Set RowBuffer = m_grd.GetRowData(RowPosition)
   If Not (RowBuffer Is Nothing) Then
      isEdit = True
      RaiseEvent ValidateEditCol(lrow, isEdit)
      DoEvents
      For i = 1 To m_grd.Columns.Count
         If (isEdit And m_ColInfo(i).isPrompt) Or m_ColInfo(i).isAlwayEdit Then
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
   m_isAutoSortColumn = False
   m_isThaiDate = True
   
   m_lEmptyDataColor = &HE0E0E0    'RGB(230, 230, 230)
   m_lDisableCellColor = &HE0E0E0    'RGB(230, 230, 230)
   m_lPromptEditColor = RGB(255, 255, 255)


End Sub

Private Sub Class_Terminate()
On Error Resume Next
   Erase m_lPromptColumn
   Erase m_ColInfo
   Set m_grd = Nothing
End Sub



Private Sub m_grd_AfterColUpdate(ByVal ColIndex As Integer)
On Error GoTo 0
Dim Data As JSRowData
   If m_ActFlag <> 1 Then Exit Sub
   m_ActFlag = 0
   If m_ActRowIdx > m_Data.ItemCount Then
      m_Data.AddDummy
   End If
   Set Data = m_grd.GetRowData(m_ActRow)
   Select Case m_ColInfo(m_ActColIdx).Format
      Case cfDate, cfDateTime
         m_Data(m_ActRowIdx, m_ActColIdx - 1) = DateDMY2YMD(Data.Value(m_ActColIdx), , , False)
      Case cfFormatInteger
         m_Data(m_ActRowIdx, m_ActColIdx - 1) = Replace(Data.Value(m_ActColIdx), ",", "")
      Case Else
         m_Data(m_ActRowIdx, m_ActColIdx - 1) = Data.Value(m_ActColIdx)
   End Select
   
   RaiseEvent ColUpdate(m_ActRowIdx, m_ActColIdx)
End Sub

Private Sub m_grd_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo 0
Dim RowIndex As Long
Dim isEdit As Boolean
   If m_grd.Columns(ColIndex).Selectable Then
      If Not m_ColInfo(ColIndex).isAlwayEdit Then
         RowIndex = m_grd.RowIndex(m_grd.Row)
         isEdit = True
         RaiseEvent ValidateEditCol(RowIndex, isEdit)
         DoEvents
         If Not isEdit Then
            Cancel = True
         End If
      End If
   End If
End Sub


Private Sub m_grd_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
   m_ActFlag = 1
   m_ActRow = Row
   m_ActRowIdx = m_grd.RowIndex(Row)
   m_ActColIdx = ColIndex
End Sub

Private Sub m_grd_ColResize(ByVal ColIndex As Integer, ByVal NewColWidth As Long, ByVal Cancel As GridEX20.JSRetBoolean)
   If Not m_isRebinding Then
      m_grd.ColumnAutoResize = False
   End If
End Sub

Private Sub m_grd_ColumnHeaderClick(ByVal Column As GridEX20.JSColumn)
On Error Resume Next
   Screen.ActiveForm.Enabled = False
   Screen.MousePointer = vbHourglass
   DoEvents
   
   If Not m_isAutoSortColumn Then GoTo EXIT_SUB
   If m_grd.ItemCount > 10000 Then GoTo EXIT_SUB
   If m_grd.SortKeys.Count > 0 Then
      If m_grd.SortKeys.Item(1).SortOrder = jgexSortAscending Then
         m_grd.SortKeys.Clear
         Call m_grd.SortKeys.Add(Column.Index, jgexSortDescending)
      Else
         m_grd.SortKeys.Clear
         Call m_grd.SortKeys.Add(Column.Index, jgexSortAscending)
      End If
   Else
      Call m_grd.SortKeys.Add(Column.Index, jgexSortDescending)
   End If
   
EXIT_SUB:
   DoEvents
   Screen.MousePointer = vbDefault
   Screen.ActiveForm.Enabled = True
End Sub


Private Sub m_grd_DblClick()
On Error GoTo 0
Dim Row As Long
   If m_pos = jgexHTCell Then
      Row = m_grd.RowIndex(m_grd.Row)
      If Row > 0 Then
         RaiseEvent RowDbClick(Row)
      End If
   End If
End Sub

Private Sub m_grd_GotFocus()
On Error Resume Next
   
   m_isGotFocus = True
   If m_lPromptCount > 0 And (m_grd.AllowEdit Or m_grd.AllowAddNew Or m_grd.AllowDelete) Then
      Screen.ActiveForm.Enabled = True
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
Dim lrow As Long
   If m_grd.Row = 0 Then Exit Sub
   
   If m_lPromptCount > 0 Then
      lCol = m_grd.col
      lrow = m_grd.RowIndex(m_grd.Row)
         
      Select Case KeyCode
         Case vbKeyReturn
            If lCol = m_lPromptColumn(m_lPromptCount) Then
               m_isChgRowByKeyReturn = True
            Else
               KeyCode = 0
               For L = 1 To m_lPromptCount - 1
                  If lCol = m_lPromptColumn(L) Then
                     m_grd.col = m_lPromptColumn(L + 1)
                     Exit For
                  End If
               Next L
            End If
            
'         Case vbKeyTab
'           'm_isChgRowByKeyReturn = True
         Case vbKeyUp, vbKeyDown ', vbKeyLeft ', vbKeyRight
            m_isChgRowByKeyArrow = True
            m_lLastPrompt = m_grd.col
      End Select
   End If
End Sub

Private Sub m_grd_KeyPress(KeyAscii As Integer)
On Error GoTo 0
   If m_grd.Row = 0 Or m_grd.col = 0 Then Exit Sub
   If KeyAscii >= 32 Then
      
      ' , = 44
      ' - = 45
      ' . = 46
      ' / = 47
      ' 0 = 48
      ' 9 = 57
      Select Case m_ColInfo(m_grd.col).Format
         Case cfnone
            'NOP
            
         Case cfInteger
            If (KeyAscii < 48 Or KeyAscii > 57) And (KeyAscii <> vbKeyBack) Then
               KeyAscii = 0
            End If
      
         Case cfFloat
            If (KeyAscii < 48 Or KeyAscii > 57) And (KeyAscii <> 46) And (KeyAscii <> vbKeyBack) Then
               KeyAscii = 0
            End If
            
         Case cfFormatInteger
            If (KeyAscii < 48 Or KeyAscii > 57) And (KeyAscii <> vbKeyBack) Then
               KeyAscii = 0
            End If
            
         Case cfFormatFloat
            If (KeyAscii < 48 Or KeyAscii > 57) And (KeyAscii <> vbKeyBack) And (KeyAscii <> 46) Then
               KeyAscii = 0
            End If
            
         Case cfDate
            If (KeyAscii < 48 Or KeyAscii > 57) And (KeyAscii <> 45) And (KeyAscii <> 47) And (KeyAscii <> vbKeyBack) Then
               KeyAscii = 0
            End If
            
         Case cfDateTime
            Select Case KeyAscii
            Case vbKeyBack, vbKeySpace, 45, 47, vbKey0 To vbKey9, 58
            Case Else
               KeyAscii = 0
            End Select
            
         
      End Select
   End If
End Sub


Private Sub m_grd_LostFocus()
On Error Resume Next
   m_isGotFocus = False
   If m_lPromptCount > 0 Then
      Screen.ActiveForm.Enabled = True
      'm_lLastPrompt = m_lPromptColumn(1)
   End If
End Sub

Private Sub m_grd_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
On Error GoTo 0
   If (Button = vbLeftButton) Then
      m_pos = m_grd.HitTest(x, Y)
   End If
End Sub

Private Sub m_grd_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
   On Error GoTo 0
   If (Button = vbLeftButton) Then
      m_pos = m_grd.HitTest(x, Y)
   End If
End Sub


Private Sub m_grd_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
Dim colCurrent As JSColumn
   
   'if GridEX isn't in edit mode and there is a current column
   If (m_isChgRowByKeyReturn And m_lPromptCount > 0) Then
      m_grd.EditMode = jgexEditModeOn
      m_isChgRowByKeyReturn = False
      m_grd.col = m_lPromptColumn(1)
   ElseIf (m_isChgRowByKeyArrow And m_lPromptCount > 0) Then
      m_grd.EditMode = jgexEditModeOn
      m_isChgRowByKeyArrow = False
      m_grd.col = IIf(m_lLastPrompt > 0, m_lLastPrompt, m_lPromptColumn(1))
   End If
   
   If (m_grd.EditMode = jgexEditModeOff) And (m_grd.col <> 0) Then
      'enter edit mode
      m_grd.EditMode = jgexEditModeOn
      'get the current column
      Set colCurrent = m_grd.Columns.ItemByPosition(m_grd.col)
      'select all the text in the cell
      If Not IsNull(m_grd.Value(colCurrent.Index)) Then
         m_grd.SelStart = 0
         m_grd.SelLength = Len(m_grd.Value(colCurrent.Index))
      End If
   End If

   m_lLastPrompt = m_grd.col
End Sub

Private Sub m_grd_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo 0
Dim i As Long
Dim RowIndex As Variant
Dim isEdit  As Boolean
   
   If RowBuffer.RowIndex <= 0 Then
      Exit Sub
   End If
   
   If m_grd.AllowEdit Then
      RowIndex = RowBuffer.GetRowIndexes
      isEdit = True
      RaiseEvent ValidateEditCol(RowIndex(1), isEdit)
      DoEvents
      For i = 1 To m_lPromptCount
         If isEdit Or m_ColInfo(m_lPromptColumn(i)).isAlwayEdit Then
            RowBuffer.CellStyle(m_lPromptColumn(i)) = "prompt"
         Else
            RowBuffer.CellStyle(m_lPromptColumn(i)) = "OddRow"
         End If
      Next i
   End If
End Sub

Private Sub m_Grd_UnboundAddNew(ByVal NewRowBookmark As GridEX20.JSRetVariant, ByVal Values As GridEX20.JSRowData)
'Dim s() As String
'Dim L As Long
'   ReDim s(0 To m_grd.Columns.count - 1)
'   For L = 1 To m_grd.Columns.count
'      Select Case m_ColInfo(L).Format
'         Case cfDate, cfDateTime
'            s(L - 1) = DateDMY2YMD(Values(L), , , False)
'         Case cfNumber, cfNumberFloat
'            s(L - 1) = Replace(Values(L), ",", "")
'         Case Else
'            s(L - 1) = Values(L)
'      End Select
'   Next L
'
'   Call m_data.Add(s)
   
End Sub

Private Sub m_Grd_UnboundDelete(ByVal RowIndex As Long, ByVal Bookmark As Variant)
On Error GoTo 0
   Call m_Data.Remove(RowIndex)
End Sub

Private Sub m_Grd_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
On Error GoTo 0
Dim L As Long
Dim d As Double

   If RowIndex <= 0 Then
      Exit Sub
   End If
   For L = 1 To m_grd.Columns.Count
      Select Case m_ColInfo(L).Format
         Case cfnone, cfInteger, cfFloat
            Values(L) = m_Data(RowIndex, L - 1)
            
         Case cfFormatInteger
            Values(L) = Format(m_Data(RowIndex, L - 1), "#,##0")
            
         Case cfFormatInteger
            Values(L) = Format(m_Data(RowIndex, L - 1), "#,##0")
            
         Case cfFormatFloat
            d = val(m_Data(RowIndex, L - 1)) * 100
            d = Fix(d) / 100
            Values(L) = Format(d, "#,##0.00")
         
         Case cfDate, cfDateTime
            Values(L) = DateYMD2DMY(m_Data(RowIndex, L - 1), m_isThaiDate, , False)
         
         Case Else
            Values(L) = m_Data(RowIndex, L - 1)
      End Select
   Next L
   
End Sub

Private Sub m_Grd_UnboundUpdate(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
'On Error GoTo 0
'Dim L As Long
'
'   For L = 1 To m_grd.Columns.count
'      Select Case m_ColInfo(L).Format
'         Case cfDate, cfDateTime
'            m_data(RowIndex, L - 1) = DateDMY2YMD(Values(L), , , False)
'         Case cfNumber, cfNumberFloat
'            m_data(RowIndex, L - 1) = Replace(Values(L), ",", "")
'         Case Else
'            m_data(RowIndex, L - 1) = Values(L)
'      End Select
'   Next L
   
End Sub

Private Sub m_grd_Validate(Cancel As Boolean)
   On Error Resume Next
   m_grd.Update
End Sub


Public Sub MoveFirst()
On Error Resume Next
   
   m_grd.MoveFirst
   m_grd.Refresh
   If Screen.ActiveControl.Name = m_grd.Name Then
      m_isChgRowByKeyArrow = True
      If m_lPromptCount > 0 And (m_grd.AllowEdit Or m_grd.AllowAddNew Or m_grd.AllowDelete) And m_Data.ItemCount > 0 Then
         Call PromptForEdit(, m_lLastPrompt)
      End If
   End If
End Sub

Public Sub MoveLast()
On Error Resume Next
   m_grd.MoveLast
   m_grd.Refresh
   If Screen.ActiveControl.Name = m_grd.Name Then
      m_isChgRowByKeyArrow = True
      If m_lPromptCount > 0 And (m_grd.AllowEdit Or m_grd.AllowAddNew Or m_grd.AllowDelete) And m_Data.ItemCount > 0 Then
         Call PromptForEdit(, m_lLastPrompt)
      End If
   End If
End Sub

Public Sub MovePrevious()
On Error Resume Next
   m_grd.MovePrevious
   m_grd.Refresh
   If Screen.ActiveControl.Name = m_grd.Name Then
      m_isChgRowByKeyArrow = True
      If m_lPromptCount > 0 And (m_grd.AllowEdit Or m_grd.AllowAddNew Or m_grd.AllowDelete) And m_Data.ItemCount > 0 Then
         Call PromptForEdit(, m_lLastPrompt)
      End If
   End If
End Sub

Public Sub MoveNext()
On Error Resume Next
   m_grd.MoveNext
   m_grd.Refresh
   If Screen.ActiveControl.Name = m_grd.Name Then
      m_isChgRowByKeyArrow = True
      If m_lPromptCount > 0 And (m_grd.AllowEdit Or m_grd.AllowAddNew Or m_grd.AllowDelete) And m_Data.ItemCount > 0 Then
         Call PromptForEdit(, m_lLastPrompt)
      End If
   End If
End Sub


