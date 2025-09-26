Attribute VB_Name = "modComboSelect"
Option Explicit
'Original created by James Haydock - Code@JamesHaydock.com

'ComboFindText API's & Constants
Private Const CB_FINDSTRING = &H14C
Private Const CB_FINDSTRINGEXACT = &H158
Private Const CB_SHOWDROPDOWN = &H14F
Private Const CB_GETDROPPEDSTATE = &H157
Private Const CB_GETDROPPEDWIDTH = &H15F
Private Const CB_SETDROPPEDWIDTH = &H160
Private Const CB_LIMITTEXT = &H141

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Integer, ByVal wParam As Integer, lParam As Any) As Long

Private Type POINTAPI
  X As Long
  Y As Long
End Type

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, lpPoint As POINTAPI) As Long
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As Long, lpPoint As POINTAPI) As Long

'Window Proc Hooking API's
Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

'Window Proc Hooking Constant's
Public Const CBO_GWL_WNDPROC = -4
Public Const WM_CONTEXTMENU = &H7B
Public Const WM_CUT = &H300
Public Const WM_PASTE = &H302

'Getting the hWnd of the Edit portion of a ComboBox
Public Declare Function GetWindow Lib "user32" (ByVal hWnd As Long, ByVal wCmd As Long) As Long
Public Const GW_OWNER = 4
Public Const GW_CHILD = 5

'Getting the hWnd of the DropDown portion of a ComboBox
Private Type RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Enum STATE_SYSTEM
  NOTPRESSED = 0
  INVISIBLE = &H8000
  PRESSED = &H8
End Enum

Private Type COMBOBOXINFO
  cbSize As Long
  rcItem As RECT
  rcButton As RECT
  stateButton As Long
  hwndCombo As Long
  hwndItem As Long
  hwndList As Long
End Type

Private Declare Function GetComboBoxInfo Lib "user32" (ByVal hWnd As Long, pcbi As COMBOBOXINFO) As Boolean

'Local variables
'Private pcolHooked As Collection
Private mlngHWndOld1 As Long
Private mlngHWndNew1 As Long
Private mlngHWndOld2 As Long
Private mlngHWndNew2 As Long

Public Function ComboFindText(hWnd As Long, Text As String, WholeString As Boolean) As Long

  Dim lngRtn As Long
  
  If WholeString Then
    lngRtn = SendMessage(hWnd, CB_FINDSTRINGEXACT, -1, ByVal Text & vbNullChar)
  Else
    lngRtn = SendMessage(hWnd, CB_FINDSTRING, -1, ByVal Text & vbNullChar)
  End If
  If lngRtn > -1 Then
    ComboFindText = lngRtn
  Else
    ComboFindText = -1
  End If

End Function

Public Property Get ComboDropDown(hWnd As Long) As Boolean
Attribute ComboDropDown.VB_MemberFlags = "400"

  ComboDropDown = SendMessage(hWnd, CB_GETDROPPEDSTATE, 0, 0)

End Property

Public Property Let ComboDropDown(hWnd As Long, ByVal ShowDropDown As Boolean)

  SendMessage hWnd, CB_SHOWDROPDOWN, ShowDropDown, 0

End Property

Public Property Get ComboDropDownWidth(hWnd As Long) As Integer

  ComboDropDownWidth = SendMessage(hWnd, CB_GETDROPPEDWIDTH, 0, 0)

End Property

Public Property Let ComboDropDownWidth(hWnd As Long, ByVal Width As Integer)

  If Width > 0 Then SendMessage hWnd, CB_SETDROPPEDWIDTH, Width, 0

End Property

Public Function MouseX(ByVal hWnd As Long) As Long

  Dim lpPoint As POINTAPI
  
  GetCursorPos lpPoint
  ScreenToClient hWnd, lpPoint
  MouseX = lpPoint.X

End Function

Public Function MouseY(ByVal hWnd As Long) As Long

  Dim lpPoint As POINTAPI
  
  GetCursorPos lpPoint
  ScreenToClient hWnd, lpPoint
  MouseY = lpPoint.Y

End Function

Public Sub HookCombo(cbo As ComboBox)

  Dim pcbi As COMBOBOXINFO
  
  On Error Resume Next
  pcbi.cbSize = Len(pcbi)
  If mlngHWndOld1 = 0 And mlngHWndOld2 = 0 Then
    If GetComboBoxInfo(cbo.hWnd, pcbi) Then
      mlngHWndOld1 = GetWindow(cbo.hWnd, GW_CHILD)
      mlngHWndOld2 = pcbi.hwndList
      If mlngHWndOld1 > 0 And mlngHWndOld2 > 0 Then
        mlngHWndNew1 = SetWindowLong(mlngHWndOld1, GWL_WNDPROC, AddressOf WindowProc1)
        mlngHWndNew2 = SetWindowLong(mlngHWndOld2, GWL_WNDPROC, AddressOf WindowProc2)
      End If
    End If
  End If

End Sub

Public Sub UnHookAll()

  On Error Resume Next
  If mlngHWndOld1 > 0 And mlngHWndOld2 > 0 Then
    SetWindowLong mlngHWndOld1, GWL_WNDPROC, mlngHWndNew1
    SetWindowLong mlngHWndOld2, GWL_WNDPROC, mlngHWndNew2
    mlngHWndOld1 = 0
    mlngHWndOld2 = 0
  End If

End Sub

Public Function WindowProc1(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

  Dim lngOldProc As Long
  
  On Error Resume Next
  If Err.Number <> 0 Then
    Err.Clear
    Exit Function
  End If
  'Debug.Print uMsg, wParam, lParam
  WindowProc1 = 0
  Select Case uMsg
    Case WM_CONTEXTMENU, WM_PASTE, WM_CUT
      '# EAT THESE MESSAGES YUM YUM ;) #
      '# - Stops the DEFAULT Context menu popping up in VB Text Boxes #
      '# - Stops CUT and PASTE operations in VB Text Boxes #
    Case Else
      'Debug.Print "WindowProc1 ", uMsg, wParam, lParam
      WindowProc1 = CallWindowProc(mlngHWndNew1, hWnd, uMsg, wParam, lParam)
  End Select

End Function

Public Function WindowProc2(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

  Dim lngOldProc As Long
  
  On Error Resume Next
  If Err.Number <> 0 Then
    Err.Clear
    Exit Function
  End If
  WindowProc2 = 0
  Select Case uMsg
    Case WM_CONTEXTMENU, WM_PASTE, WM_CUT
      '# EAT THESE MESSAGES YUM YUM ;) #
      '# - Stops the DEFAULT Context menu popping up in VB Text Boxes #
      '# - Stops CUT and PASTE operations in VB Text Boxes #
'    Case 418
'      Debug.Print "WindowProc2 Test " & uMsg, wParam, lParam
'      WindowProc2 = CallWindowProc(mlngHWndNew2, hWnd, uMsg, wParam, lParam)
'      CallWindowProc mlngHWndNew1, mlngHWndOld1, 256, 13, 1835009 'uMsg, wParam, lParam '257, 70, -1071579135 '256, 13, 1835009 '176, 0, 0
    Case Else
      'Debug.Print "WindowProc2 ", uMsg, wParam, lParam
      WindowProc2 = CallWindowProc(mlngHWndNew2, hWnd, uMsg, wParam, lParam)
  End Select

End Function
