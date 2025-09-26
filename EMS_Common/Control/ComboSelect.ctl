VERSION 5.00
Begin VB.UserControl ComboSelect 
   ClientHeight    =   840
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1935
   ScaleHeight     =   840
   ScaleWidth      =   1935
   Begin VB.Timer tmr 
      Enabled         =   0   'False
      Left            =   60
      Top             =   360
   End
   Begin VB.ComboBox cbo 
      CausesValidation=   0   'False
      Height          =   315
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   1935
   End
End
Attribute VB_Name = "ComboSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Original created by James Haydock - Code@JamesHaydock.com

'Please note the usage of Property Let DropDownWidth (See property)

'Enum specifying what is permitted to be typed into the combobox
Public Enum cbsLockLevel
  cbsNone
  cbsOffice
  cbsFull
End Enum

'Default Property Values:
Private Const mCenmLockLevel As Integer = cbsFull
Private Const mClngChangedInterval As Long = 0
Private Const cMaxLenghtDefault As Long = 100
Private Const mCblnDateComplete As Boolean = False

'Property Variables:
Private menmLockLevel As cbsLockLevel
Private mblnDateComplete As Boolean

'Private Variables
Private mintKeyValue As Integer
Private mblnChangedEnabled As Boolean
Private mblnChangedBefore As Boolean
Private mblnIgnore As Boolean
Private mMaxLenght As Integer

'Public Events
Public Event Change()
Public Event Changed()
Public Event Click()
Public Event Clicked()
Public Event KeyDown(KeyCode As Integer, Shift As Integer)
Public Event KeyPress(KeyAscii As Integer)
Public Event KeyUp(KeyCode As Integer, Shift As Integer)

'Array Mirror Dynamic
Private arrayText1() As String
Private arrayText1Temp() As String
Private arrayText2() As String
Private arrayText2Temp() As String

Private arrayTextFirst() As String
Private arrayTextFirstTemp() As String
Private arrayTextLast() As String
Private arrayTextLastTemp() As String

Private arrayValueString() As String
Private arrayValueStringTemp() As String
Private arrayValueLong() As Long
Private arrayValueLongTemp() As Long
Private arrayText2Count As Long
Private mValidate As Boolean

Private lRoleName As String


Public Property Get gArrayText1() As String()
  gArrayText1 = arrayText1
End Property

Public Property Get gArrayText2() As String()
  gArrayText2 = arrayText2
End Property

Public Property Get gArrayTextFirst() As String()
  gArrayTextFirst = arrayTextFirst
End Property

Public Property Get gArrayTextLast() As String()
  gArrayTextLast = arrayTextLast
End Property

Public Property Get gArrayValueLong() As Long()
  gArrayValueLong = arrayValueLong
End Property

Public Property Get gArrayValueString() As String()
  gArrayValueString = arrayValueString
End Property

Public Property Get gArrayText2Count() As Long
  gArrayText2Count = arrayText2Count
End Property

Public Sub AddItemData(Text1 As String, Optional Text2 As String = "", Optional ValueStr As String = "", Optional value As Long = -1, Optional ValueFirst As String = "", Optional ValueLast As String = "")
   Dim i As Long
   cbo.AddItem Text1
   If value <> -1 Then
      cbo.ItemData(cbo.NewIndex) = value
   End If
      
   ''Begin เพิ่ม Text2
   arrayText2Count = arrayText2Count + 1

   ReDim Preserve arrayText1(arrayText2Count)
   ReDim Preserve arrayText2(arrayText2Count)
   ReDim Preserve arrayTextFirst(arrayText2Count)
   ReDim Preserve arrayTextLast(arrayText2Count)
   ReDim Preserve arrayValueLong(arrayText2Count)
   ReDim Preserve arrayValueString(arrayText2Count)
 
   arrayText1(arrayText2Count - 1) = Text1
   arrayText2(arrayText2Count - 1) = Text2
   arrayTextFirst(arrayText2Count - 1) = ValueFirst
   arrayTextLast(arrayText2Count - 1) = ValueLast
   arrayValueLong(arrayText2Count - 1) = value
   arrayValueString(arrayText2Count - 1) = ValueStr
   
   
End Sub

Public Property Get ValidateData() As Boolean

  ValidateData = mValidate

End Property

'Public Property Let MaxLenght(ByVal value As Integer)
'  mMaxLenght = value
'End Property
'
'Public Property Get MaxLenght() As Integer
'  If mMaxLenght <= 0 Then
'      mMaxLenght = cDefault
'  End If
'  MaxLenght = mMaxLenght
'End Property

Public Property Let ValidateData(ByVal value As Boolean)

  mValidate = value
  PropertyChanged "ValidateData"

End Property

Public Property Get BackColor() As OLE_COLOR

  BackColor = cbo.BackColor

End Property

Public Property Let BackColor(ByVal color As OLE_COLOR)

  cbo.BackColor() = color
  PropertyChanged "BackColor"

End Property

Private Sub cbo_Change()

 RaiseEvent Change

End Sub

Private Sub cbo_Click()
If mblnIgnore Then Exit Sub

  If mblnChangedEnabled Then
    tmr.Enabled = False
    tmr.Enabled = True
    mblnChangedBefore = True
  End If
  RaiseEvent Click

End Sub

Private Sub cbo_KeyDown(KeyCode As Integer, Shift As Integer)

  RaiseEvent KeyDown(KeyCode, Shift)
  mintKeyValue = KeyCode
  Select Case menmLockLevel
    Case cbsFull
      KeyCode = KeyDownLockFull(KeyCode)
  End Select

End Sub

Private Sub cbo_KeyPress(KeyAscii As Integer)

'  If mMaxLenght <= 0 Then
'   mMaxLenght = cDefault - 1
'  End If
  
  If Len(cbo) <= (cMaxLenghtDefault - 1) Then
      RaiseEvent KeyPress(KeyAscii)
      mintKeyValue = KeyAscii
      Select Case menmLockLevel
        Case cbsOffice
          KeyAscii = KeyPressLockOffice(KeyAscii)
        Case cbsFull
          KeyAscii = KeyPressLockFull(KeyAscii)
      End Select
   Else
      If KeyAscii <> 8 Then KeyAscii = 0
      
   End If

End Sub

Private Sub cbo_KeyUp(KeyCode As Integer, Shift As Integer)

  RaiseEvent KeyUp(KeyCode, Shift)

End Sub

Public Property Get ChangedInterval() As Long

  ChangedInterval = tmr.Interval

End Property

Public Property Let ChangedInterval(v As Long)

  Select Case v
    Case Is < 0
      ChangedInterval = 0
    Case 0
      mblnChangedEnabled = False
      tmr.Interval = v
    Case Else
      mblnChangedEnabled = True
      tmr.Interval = v
  End Select

End Property

Public Sub Clear()

  cbo.Clear

End Sub

Public Sub ClearItems()

   Call Clear

   arrayText2Count = 0

   ReDim arrayText1(0) As String
   ReDim arrayText2(0) As String
   ReDim arrayTextFirst(0) As String
   ReDim arrayTextLast(0) As String
   ReDim arrayValueLong(0) As Long
   ReDim arrayValueString(0) As String

End Sub

Public Property Get DateComplete() As Boolean

  DateComplete = mblnDateComplete

End Property

Public Property Let DateComplete(v As Boolean)

  mblnDateComplete = v

End Property

Public Property Get DropDown() As Boolean

  DropDown = ComboDropDown(cbo.hwnd)

End Property

Public Property Let DropDown(ShowDropDown As Boolean)

  Dim mpcMousePointer As MousePointerConstants
  
  mpcMousePointer = MousePointer
  ComboDropDown(cbo.hwnd) = ShowDropDown
  MousePointer = mpcMousePointer

End Property

Public Property Get DropDownWidth() As Integer
Attribute DropDownWidth.VB_MemberFlags = "400"

  DropDownWidth = ComboDropDownWidth(cbo.hwnd)

End Property

Public Property Let DropDownWidth(ByVal Width As Integer)
'This property must be set early on e.g. at the start of
'a form load event otherwise it won't work properly
'Width is in pixels

  If Width < ScaleX(cbo.Width, UserControl.ScaleMode, vbPixels) Then
    ComboDropDownWidth(cbo.hwnd) = ScaleX(cbo.Width, UserControl.ScaleMode, vbPixels)
  Else
    ComboDropDownWidth(cbo.hwnd) = Width
  End If

End Property

Public Property Get Enabled() As Boolean

  Enabled = UserControl.Enabled

End Property

Public Property Let Enabled(v As Boolean)

  UserControl.Enabled = v
  cbo.Enabled = v
  
  'any case
  cbo.BackColor = COLOR_ENABLED_TEXT

End Property

Public Property Get Font() As Font

  Set Font = cbo.Font
  UserControl_Resize

End Property

Public Property Set Font(ByVal New_Font As Font)

  Set cbo.Font = New_Font
  PropertyChanged "Font"

End Property

Public Property Get ForeColor() As OLE_COLOR

  ForeColor = cbo.ForeColor

End Property

Public Property Let ForeColor(ByVal color As OLE_COLOR)

  cbo.ForeColor() = color
  PropertyChanged "ForeColor"

End Property

Private Function KeyDownLockFull(KeyCode As Integer) As Integer

  Dim lngCount As Long, lngPos As Long
  Dim strText As String

  KeyDownLockFull = KeyCode
  Select Case KeyCode
    Case 46 'Delete
      KeyDownLockFull = 0
      lngPos = cbo.SelStart
      If cbo.SelLength > 0 Then
        If cbo.SelLength = Len(cbo) Then
          KeyDownLockFull = 46
          Exit Function
        End If
        strText = Left(cbo, lngPos) & Right(cbo, Len(cbo) - lngPos - cbo.SelLength)
        lngCount = ComboFindText(cbo.hwnd, strText, True)
        If lngCount > -1 Then
          cbo.listindex = lngCount
          cbo.SelStart = lngPos
          cbo.SelLength = 0
          Exit Function
        End If
        strText = Left(cbo, lngPos)
      Else
        If lngPos = Len(cbo) Then Exit Function
        strText = Left(cbo, lngPos) & Right(cbo, Len(cbo) - lngPos - 1)
        lngCount = ComboFindText(cbo.hwnd, strText, True)
        If lngCount > -1 Then
          cbo.listindex = lngCount
          cbo.SelStart = lngPos
          cbo.SelLength = 0
          Exit Function
        End If
        strText = Left(cbo, lngPos)
        If strText = "" Then
          cbo = ""
          Exit Function
        End If
      End If
      lngCount = ComboFindText(cbo.hwnd, strText, False)
      If lngCount > -1 Then
        cbo.listindex = lngCount
        cbo.SelStart = Len(strText)
        cbo.SelLength = Len(cbo) - cbo.SelStart
      End If
  End Select

End Function

Private Function KeyPressLockFull(KeyAscii As Integer) As Integer

  Dim lngCount As Long, lngPos As Long
  Dim strText As String

  KeyPressLockFull = KeyAscii
  Select Case KeyAscii
    Case 13 'Enter
      If cbo.SelLength > 0 Then
        cbo.SelStart = Len(cbo)
        cbo.SelLength = 0
      End If
      If mblnChangedBefore Then
        mblnChangedBefore = False
        RaiseEvent Changed
      End If
      RaiseEvent Clicked
      Exit Function
    Case 47 'Slash /
      lngPos = cbo.SelStart
      If mblnDateComplete And Left(Right(cbo, Len(cbo) - lngPos + 1), 1) = "/" Then
        KeyPressLockFull = 0
        Exit Function
      End If
    Case 8 'Backspace
      KeyPressLockFull = 0
      lngPos = cbo.SelStart
      If cbo.SelLength > 0 Then
        If cbo.SelLength = Len(cbo) Then
          KeyPressLockFull = 8
          Exit Function
        End If
        strText = Left(cbo, lngPos) & Right(cbo, Len(cbo) - lngPos - cbo.SelLength)
        lngCount = ComboFindText(cbo.hwnd, strText, True)
        If lngCount > -1 Then
          cbo.listindex = lngCount
          cbo.SelStart = lngPos
          cbo.SelLength = 0
          Exit Function
        End If
        strText = Left(cbo, lngPos)
        lngCount = ComboFindText(cbo.hwnd, strText, True)
        If lngCount > -1 Then
          cbo.listindex = lngCount
          cbo.SelStart = Len(strText)
          cbo.SelLength = 0
          Exit Function
        End If
        lngCount = ComboFindText(cbo.hwnd, strText, False)
        If lngCount > -1 Then
          cbo.listindex = lngCount
          cbo.SelStart = Len(strText) - 1
          cbo.SelLength = Len(cbo) - cbo.SelStart
          Exit Function
        End If
      Else
        If lngPos > 0 Then
          strText = Left(cbo, lngPos - 1) & Right(cbo, Len(cbo) - lngPos)
          lngCount = ComboFindText(cbo.hwnd, strText, True)
          If lngCount > -1 Then
            cbo.listindex = lngCount
            cbo.SelStart = lngPos - 1
            cbo.SelLength = 0
            Exit Function
          End If
          strText = Left(cbo, lngPos - 1)
          If strText = "" Then
            cbo = ""
            Exit Function
          End If
          lngCount = ComboFindText(cbo.hwnd, strText, True)
          If lngCount > -1 Then
            cbo.listindex = lngCount
            cbo.SelStart = Len(strText)
            cbo.SelLength = 0
            Exit Function
          End If
          lngCount = ComboFindText(cbo.hwnd, strText, False)
          If lngCount > -1 Then
            cbo.listindex = lngCount
            cbo.SelStart = Len(strText)
            cbo.SelLength = Len(cbo) - cbo.SelStart
            Exit Function
          End If
        Else
          Exit Function
        End If
      End If
  End Select
  
  lngPos = cbo.SelStart
  strText = Left(cbo, lngPos) & Chr(KeyAscii) & Right(cbo, Len(cbo) - lngPos - cbo.SelLength)
  lngCount = ComboFindText(cbo.hwnd, strText, True)
  If lngCount > -1 Then
    KeyPressLockFull = 0
    cbo.listindex = lngCount
    If mblnDateComplete And Left(Right(cbo, Len(cbo) - lngPos - 1), 1) = "/" Then
      cbo.SelStart = lngPos + 2
    Else
      cbo.SelStart = lngPos + 1
    End If
    cbo.SelLength = Len(cbo) - cbo.SelStart
    Exit Function
  End If
  strText = Left(cbo, lngPos) & Chr(KeyAscii)
  lngCount = ComboFindText(cbo.hwnd, strText, False)
  If lngCount > -1 Then
    KeyPressLockFull = 0
    cbo.listindex = lngCount
    If mblnDateComplete And Left(Right(cbo, Len(cbo) - lngPos - 1), 1) = "/" Then
      cbo.SelStart = Len(strText) + 1
    Else
      cbo.SelStart = Len(strText)
    End If
    cbo.SelLength = Len(cbo) - cbo.SelStart
    Exit Function
  End If
  KeyPressLockFull = 0

End Function

Private Function KeyPressLockOffice(KeyAscii As Integer) As Integer

  Dim lngCount As Long, lngPos As Long
  Dim strText As String

  KeyPressLockOffice = KeyAscii
  Select Case KeyAscii
    Case 13 'Enter
      If cbo.SelLength > 0 Then
        cbo.SelStart = Len(cbo)
        cbo.SelLength = 0
      End If
      If mblnChangedBefore Then
        mblnChangedBefore = False
        RaiseEvent Changed
      End If
      RaiseEvent Clicked
      Exit Function
    Case 32 'Space
      'Don't allow accidental spaces at the start of a combo entry
      If Len(cbo) = 0 Then
        KeyPressLockOffice = 0
        Exit Function
      End If
    Case 47 'Slash /
      lngPos = cbo.SelStart
      If mblnDateComplete And Left(Right(cbo, Len(cbo) - lngPos + 1), 1) = "/" Then
        KeyPressLockOffice = 0
        Exit Function
      End If
    Case 8 'Backspace
      Exit Function
  End Select
  
  lngPos = cbo.SelStart
  strText = Left(cbo, lngPos) & Chr(KeyAscii) & Right(cbo, Len(cbo) - lngPos - cbo.SelLength)
  lngCount = ComboFindText(cbo.hwnd, strText, True)
  If lngCount > -1 Then
    KeyPressLockOffice = 0
    cbo.listindex = lngCount
    If mblnDateComplete And Left(Right(cbo, Len(cbo) - lngPos - 1), 1) = "/" Then
      cbo.SelStart = lngPos + 2
    Else
      cbo.SelStart = lngPos + 1
    End If
    cbo.SelLength = 0
    Exit Function
  End If
  strText = Left(cbo, lngPos) & Chr(KeyAscii)
  lngCount = ComboFindText(cbo.hwnd, strText, False)
  If lngCount > -1 Then
    KeyPressLockOffice = 0
    cbo.listindex = lngCount
    If mblnDateComplete And Left(Right(cbo, Len(cbo) - lngPos - 1), 1) = "/" Then
      cbo.SelStart = Len(strText) + 1
    Else
      cbo.SelStart = Len(strText)
    End If
    cbo.SelLength = Len(cbo) - cbo.SelStart
    Exit Function
  End If

End Function

Public Property Get ListCount() As Integer
Attribute ListCount.VB_MemberFlags = "400"

  ListCount = cbo.ListCount

End Property

Public Property Get Locked() As Boolean
   Locked = cbo.Locked
End Property

Public Property Let Locked(Flag As Boolean)
   cbo.Locked = Flag
   
   Select Case Flag
      Case True
         If Me.Enabled = True Then
            cbo.BackColor = COLOR_DISABLED_TEXT
         Else
            cbo.BackColor = COLOR_ENABLED_TEXT
         End If
      Case False
         cbo.BackColor = COLOR_ENABLED_TEXT
   End Select
   UserControl.Extender.TabStop = Not Flag
   
End Property

Public Property Get LockLevel() As cbsLockLevel

  LockLevel = menmLockLevel

End Property

Public Property Let LockLevel(v As cbsLockLevel)

  Select Case v
    Case Is < 0
      v = 0
    Case Is > 3
      v = 3
  End Select
  menmLockLevel = v

End Property

Public Sub RemoveItem()

  If cbo.listindex > -1 Then
    cbo.RemoveItem cbo.listindex
  End If

End Sub

Public Sub SelectCurrent()

  Dim lngRow As Long
  
  lngRow = ComboFindText(cbo.hwnd, cbo, True)
  If lngRow > -1 Then cbo.listindex = lngRow

End Sub

Public Sub SelectItem(index As Variant)

  Dim lngRow As Long
  
  Select Case VarType(index)
    Case vbInteger, vbLong
      If index > -1 And index < cbo.ListCount - 1 Then cbo.listindex = index
    Case vbString
      lngRow = ComboFindText(cbo.hwnd, CStr(index), True)
      If lngRow > -1 Then cbo.listindex = lngRow
  End Select

End Sub

Public Sub SelectValue(index As Long)

  Dim lngRow As Long
  
  For lngRow = 0 To cbo.ListCount - 1
    If cbo.ItemData(lngRow) = index Then
      cbo.listindex = lngRow
      Exit For
    End If
  Next lngRow

End Sub

Public Sub SetFocus()
   cbo.SetFocus
End Sub

Public Property Get Text() As String

  Text = cbo

End Property

Public Sub TextClear()

  cbo = ""
  RaiseEvent KeyUp(0, 0)
  RaiseEvent KeyDown(0, 0)
  RaiseEvent KeyPress(0)

End Sub

Private Sub tmr_Timer()

  tmr.Enabled = False
  If mblnChangedBefore Then
    mblnChangedBefore = False
    RaiseEvent Changed
  End If

End Sub

Private Sub UserControl_EnterFocus()

  If Ambient.UserMode Then
    HookCombo cbo
  End If

End Sub

Private Sub UserControl_ExitFocus()

  Dim lngCount As Long

  Select Case menmLockLevel
    Case cbsOffice
      cbo = Trim$(cbo)
      lngCount = ComboFindText(cbo.hwnd, cbo, True)
      If lngCount > -1 Then cbo.listindex = lngCount
  End Select
  If mblnChangedBefore Then
    mblnChangedBefore = False
    RaiseEvent Changed
  End If
  If Ambient.UserMode Then
    UnHookAll
  End If
  DoEvents

End Sub

Private Sub UserControl_InitProperties()

  LockLevel = mCenmLockLevel
  ChangedInterval = mClngChangedInterval
  DateComplete = mCblnDateComplete

End Sub

Private Sub UserControl_Initialize()

  cbo.Font = UserControl.Font
   mValidate = True

End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)

  LockLevel = PropBag.ReadProperty("LockLevel", mCenmLockLevel)
  ChangedInterval = PropBag.ReadProperty("ChangedInterval", mClngChangedInterval)
  DateComplete = PropBag.ReadProperty("DateComplete", mCblnDateComplete)
  Set cbo.Font = PropBag.ReadProperty("Font", Ambient.Font)
  cbo.BackColor = PropBag.ReadProperty("BackColor", &H80000005)
  cbo.ForeColor = PropBag.ReadProperty("ForeColor", &H80000008)
  mValidate = PropBag.ReadProperty("ValidateData", True)
  lRoleName = PropBag.ReadProperty("RoleName", "")

End Sub

Private Sub UserControl_Resize()

  cbo.Move 0, 0, Width
  UserControl.Height = cbo.Height

End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)

  PropBag.WriteProperty "LockLevel", LockLevel, mCenmLockLevel
  PropBag.WriteProperty "ChangedInterval", ChangedInterval, mClngChangedInterval
  PropBag.WriteProperty "DateComplete", DateComplete, mCblnDateComplete
  PropBag.WriteProperty "Font", cbo.Font, Ambient.Font
  PropBag.WriteProperty "BackColor", cbo.BackColor, &H80000005
  PropBag.WriteProperty "ForeColor", cbo.ForeColor, &H80000008
  PropBag.WriteProperty "ValidateData", mValidate, True
  PropBag.WriteProperty "RoleName", lRoleName, ""

End Sub

Public Property Get value() As Variant
Attribute value.VB_MemberFlags = "400"

  If cbo.listindex = -1 Then
    value = Null
  Else
    value = cbo.ItemData(cbo.listindex)
  End If

End Property

Public Property Get listindex() As Long
   
   listindex = cbo.listindex
End Property

Public Property Let listindex(index As Long)
    cbo.listindex = index
End Property

Public Property Get roleName() As String
    roleName = lRoleName
End Property

Public Property Let roleName(value As String)
    lRoleName = value
End Property

Public Property Get CardID() As String
   If cbo.listindex > -1 And cbo.listindex < arrayText2Count Then
       CardID = arrayValueString(cbo.listindex)
   End If
End Property

Public Property Get Position() As String
   If cbo.listindex > -1 And cbo.listindex < arrayText2Count Then
       Position = arrayText2(cbo.listindex)
   End If
End Property

Public Property Get Text2() As Variant
   If cbo.listindex > -1 And cbo.listindex < arrayText2Count Then
       Text2 = arrayText2(cbo.listindex)
   End If
End Property

Public Property Get TextFirst() As Variant
   If cbo.listindex > -1 And cbo.listindex < arrayText2Count Then
       TextFirst = arrayTextFirst(cbo.listindex)
   End If
End Property

Public Property Get TextLast() As Variant
   If cbo.listindex > -1 And cbo.listindex < arrayText2Count Then
       TextLast = arrayTextLast(cbo.listindex)
   End If
End Property

Public Property Get ValueStr() As Variant
   If cbo.listindex > -1 And cbo.listindex < arrayText2Count Then
       ValueStr = arrayValueString(cbo.listindex)
   End If
End Property

Public Sub TextStamp(Optional txt As String = "")

   Me.Text = txt

End Sub

Public Property Let Text(txt As String)
 Dim index As Integer

   cbo.Text = txt
   For index = 0 To cbo.ListCount - 1
      If cbo.List(index) = txt Then
         cbo.listindex = index
      End If
   Next index

End Property


Public Property Let value(v As Variant)

  Dim lngCount As Long
  
  If IsNull(v) Then
    mblnIgnore = True
    cbo = ""
    cbo.listindex = -1
    mblnIgnore = False
  Else
    For lngCount = 0 To cbo.ListCount - 1
      If cbo.ItemData(lngCount) = v Then
        cbo.listindex = lngCount
        Exit Property
      End If
    Next
    cbo.listindex = -1
  End If

End Property


Public Property Let Clone(model As ComboSelect)
   Dim model_arrayText1() As String
   Dim model_arrayText2() As String
   Dim model_arrayTextFirst() As String
   Dim model_arrayTextLast() As String
   Dim model_arrayValueString() As String
   Dim model_arrayValueLong() As Long
   Dim model_arrayText2Count As Long
   Dim i As Long

   If model Is Nothing Then GoTo BEFORE_EXIT:
   model_arrayText2Count = model.gArrayText2Count
   
   If model_arrayText2Count < 1 Then GoTo BEFORE_EXIT:
   
   ReDim model_arrayText1(model_arrayText2Count)
   ReDim model_arrayText2(model_arrayText2Count)
   ReDim model_arrayTextFirst(model_arrayText2Count)
   ReDim model_arrayTextLast(model_arrayText2Count)
   ReDim model_arrayValueString(model_arrayText2Count)
   ReDim model_arrayValueLong(model_arrayText2Count)
   
   model_arrayText1 = model.gArrayText1
   model_arrayText2 = model.gArrayText2
   model_arrayTextFirst = model.gArrayTextFirst
   model_arrayTextLast = model.gArrayTextLast
   model_arrayValueLong = model.gArrayValueLong
   model_arrayValueString = model.gArrayValueString

   cbo.Clear

   For i = 0 To model_arrayText2Count - 1
      Call AddItemData(model_arrayText1(i), model_arrayText2(i), model_arrayValueString(i), model_arrayValueLong(i), model_arrayTextFirst(i), model_arrayTextLast(i))
   Next i
BEFORE_EXIT:
 End Property

