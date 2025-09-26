Attribute VB_Name = "modSkin"
Option Explicit
Global gCurHwnd As Long
Global gPrevProc As Long

Public gFObjColl As Collection
Public gFObjHwnd As Collection

Global gConColl As Collection
Global gConHwnd As Collection

Global gCmdColl As Collection
Global gCmdHwnd As Collection

Global gFCmdColl As Collection
Global gFCmdHwnd As Collection

Global gF2CmdColl As Collection
Global gF2CmdHwnd As Collection

Global gFormColl As Collection
Global gFormHwnd As Collection

Global gMsgBoxHwnd As Collection
Global gShowWait As Boolean
Public Enum eHookOnID
   eControl = 0
   eForm1 = 1
   eForm2 = 2
End Enum

Private Type BITMAP '14 bytes
        bmType As Long
        bmWidth As Long
        bmHeight As Long
        bmWidthBytes As Long
        bmPlanes As Integer
        bmBitsPixel As Integer
        bmBits As Long
End Type

Public Type RECT
        Left As Long
        Top As Long
        Right As Long
        Bottom As Long
End Type

Global Const HWND_TOPMOST = -1
Private Const HWND_NOTOPMOST = -2
Global Const SWP_NOMOVE = 2
Global Const SWP_NOSIZE = 1

Public Const SB_HORZ = 0
Public Const SB_VERT = 1
Public Const SB_BOTH = 3

Public Const HTCAPTION = 2
Public Const WM_NCLBUTTONDOWN = &HA1

Public Const WM_DISPLAYCHANGE = &H7E
Public Const HWND_BROADCAST = &HFFFF&
Public Const EWX_REBOOT = 2

Public Const DM_BITSPERPEL = &H40000
Public Const DM_PELSWIDTH = &H80000
Public Const DM_PELSHEIGHT = &H100000
Public Const CDS_UPDATEREGISTRY = &H1
Public Const CDS_TEST = &H4
Public Const DISP_CHANGE_SUCCESSFUL = 0
Public Const DISP_CHANGE_RESTART = 1
Public Const BITSPIXEL = 12


Private Const HS_SOLID = 8
Private Const BS_SOLID = 0

Global Const IG_PRINT_FULL_PAGE = 0
Global Const IG_DISPLAY_FIT_TO_WINDOW = 0
Global Const IG_DISPLAY_FIT_TO_WIDTH = 1
Global Const IG_DISPLAY_FIT_TO_HEIGHT = 2
Global Const IG_DISPLAY_FIT_1_TO_1 = 3


Global Const MODE_PRINTDRIVER = 7
Global Const MODE_PRINT_ADJUST = 13


Global Const SB_THUMBPOSITION = 4

Public Declare Function ShowScrollBar Lib "user32" (ByVal hwnd As Long, ByVal wBar As Long, ByVal bShow As Long) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hdc As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Public Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xsrc As Long, ByVal ysrc As Long, ByVal dwRop As Long) As Long
Public Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetObject Lib "gdi32" Alias "GetObjectA" ( _
   ByVal hObject As Long, _
   ByVal nCount As Long, _
   lpObject As Any) As Long
Private Declare Function GetWindowRect Lib "user32" ( _
   ByVal hwnd As Long, _
   lpRect As RECT) As Long
Private Declare Function CreateRoundRectRgn Lib "gdi32" ( _
   ByVal x1 As Long, _
   ByVal y1 As Long, _
   ByVal x2 As Long, _
   ByVal y2 As Long, _
   ByVal x3 As Long, _
   ByVal Y3 As Long) As Long
Private Declare Function SetWindowRgn Lib "user32" ( _
   ByVal hwnd As Long, _
   ByVal hRgn As Long, _
   ByVal bRedraw As Boolean) As Long
Public Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare Function GDIGetObject Lib "gdi32" Alias "GetObjectA" (ByVal hObject As Long, ByVal nCount As Long, lpObject As Any) As Long

Private Declare Function GetBkColor Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hdc As Long, lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function InvalidateRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT, ByVal bErase As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Public Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Public Declare Function SetRect Lib "user32" (lpRect As RECT, ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As Long
Private Declare Function MulDiv Lib "kernel32" (ByVal nNumber As Long, ByVal nNumerator As Long, ByVal nDenominator As Long) As Long

Public Declare Function SetTextColor Lib "gdi32" (ByVal hdc As Long, ByVal crColor As Long) As Long

Private Declare Function SetBkMode Lib "gdi32" (ByVal hdc As Long, ByVal nBkMode As Long) As Long
Private Declare Function DrawText Lib "user32" Alias "DrawTextA" (ByVal hdc As Long, ByVal lpStr As String, ByVal nCount As Long, lpRect As RECT, ByVal wFormat As Long) As Long

Public Declare Function DrawFocusRect Lib "user32" (ByVal hdc As Long, lpRect As RECT) As Long

Public Declare Function CreateDC Lib "gdi32" Alias "CreateDCA" (ByVal lpDriverName As String, ByVal lpDeviceName As String, ByVal lpOutput As String, ByVal lpInitData As Any) As Long

Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Public Declare Function ReleaseCapture Lib "user32" () As Long

Private Const DT_CENTER = &H1
Private Const SRCCOPY = &HCC0020 ' (DWORD) dest = source

Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Public Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private Declare Function CreateFont Lib "gdi32" Alias "CreateFontA" (ByVal h As Long, ByVal w As Long, ByVal E As Long, ByVal O As Long, ByVal w As Long, ByVal i As Long, ByVal u As Long, ByVal s As Long, ByVal c As Long, ByVal OP As Long, ByVal CP As Long, ByVal Q As Long, ByVal PAF As Long, ByVal F As String) As Long
Private Const MODULE_NAME As String = "modSkin"
Private Declare Function StretchBlt Lib "gdi32" ( _
   ByVal hdc As Long, _
   ByVal x As Long, _
   ByVal y As Long, _
   ByVal nWidth As Long, _
   ByVal nHeight As Long, _
   ByVal hSrcDC As Long, _
   ByVal xsrc As Long, _
   ByVal ysrc As Long, _
   ByVal nSrcWidth As Long, _
   ByVal nSrcHeight As Long, _
   ByVal dwRop As Long) As Long
   
'used with fnWeight
Const FW_DONTCARE = 0
Const FW_THIN = 100
Const FW_EXTRALIGHT = 200
Const FW_LIGHT = 300
Const FW_NORMAL = 400
Const FW_MEDIUM = 500
Const FW_SEMIBOLD = 600
Const FW_BOLD = 700
Const FW_EXTRABOLD = 800
Const FW_HEAVY = 900
Const FW_BLACK = FW_HEAVY
Const FW_DEMIBOLD = FW_SEMIBOLD
Const FW_REGULAR = FW_NORMAL
Const FW_ULTRABOLD = FW_EXTRABOLD
Const FW_ULTRALIGHT = FW_EXTRALIGHT
'used with fdwCharSet
Const ANSI_CHARSET = 0
Const DEFAULT_CHARSET = 1
Const SYMBOL_CHARSET = 2
Const SHIFTJIS_CHARSET = 128
Const HANGEUL_CHARSET = 129
Const CHINESEBIG5_CHARSET = 136
Const OEM_CHARSET = 255
'used with fdwOutputPrecision
Const OUT_CHARACTER_PRECIS = 2
Const OUT_DEFAULT_PRECIS = 0
Const OUT_DEVICE_PRECIS = 5
'used with fdwClipPrecision
Const CLIP_DEFAULT_PRECIS = 0
Const CLIP_CHARACTER_PRECIS = 1
Const CLIP_STROKE_PRECIS = 2
'used with fdwQuality
Const DEFAULT_QUALITY = 0
Const DRAFT_QUALITY = 1
Const PROOF_QUALITY = 2
'used with fdwPitchAndFamily
Const DEFAULT_PITCH = 0
Const FIXED_PITCH = 1
Const VARIABLE_PITCH = 2
'used with SetBkMode
Const OPAQUE = 2
Const TRANSPARENT = 1


Private Const LOGPIXELSY = 90
Public Const WM_PAINT = &HF
Public Const WM_KILLFOCUS = &H8
Public Const WM_LBUTTONDOWN = &H201
Public Const WM_LBUTTONUP = &H202
Public Const BM_SETSTATE = &HF3
Public Const WM_ERASEBKGND = &H14


Public Const GWL_WNDPROC = (-4)

Private mControl As Object
Private mControlHK As Object
Private mCalled As Boolean
Public Enum gCommandType
   tNormal = 0
   tMouseDown = 1
   tDisableDown = 2
End Enum

Private Const MOD_ALT = &H1
Private Const MOD_CONTROL = &H2
Private Const MOD_SHIFT = &H4
Private Const PM_REMOVE = &H1
Private Const WM_HOTKEY = &H312
Private Type POINTAPI
    x As Long
    y As Long
End Type
Private Type Msg
    hwnd As Long
    Message As Long
    wParam As Long
    lParam As Long
    time As Long
    pt As POINTAPI
End Type

Public Enum fxBackgroundStyleConst
   fxBitBltBackgroundStyle = 0
   fxFormBackgroundStyle = 1
   fxTiledBackgroundStyle = 2
   fxStretchBackgroundStyle = 3
   fxCenterBackgroundStyle = 4
   fxAndBackgroundStyle = &H100
End Enum


Private Declare Function RegisterHotKey Lib "user32" (ByVal hwnd As Long, ByVal id As Long, ByVal fsModifiers As Long, ByVal vk As Long) As Long
Private Declare Function UnregisterHotKey Lib "user32" (ByVal hwnd As Long, ByVal id As Long) As Long
Private Declare Function PeekMessage Lib "user32" Alias "PeekMessageA" (lpMsg As Msg, ByVal hwnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Function WaitMessage Lib "user32" () As Long
Private mCancel As Boolean

Private mTabIndex As Long


Public Property Let LetForm(pValue As Form)
   If gFormColl Is Nothing Then
      Set gFormColl = New Collection
      Set gFormHwnd = New Collection
   End If
   Call gFormColl.Add(pValue)
   Call gFormHwnd.Add(pValue.hwnd)
End Property

Public Sub RemoveForm()
   If gFormColl.Count > 0 Then
      Call gFormColl.Remove(gFormColl.Count)
      Call gFormHwnd.Remove(gFormHwnd.Count)
   End If
End Sub

Public Property Let ControlHK(pValue As Object)
   Set mControlHK = pValue
End Property
Public Property Let CancelRegister(pValue As Boolean)
   mCancel = pValue
End Property

Public Sub ProcessMessages()
'   Dim Message As Msg
'   Dim ctl As control
'   Do While Not mCancel
'      WaitMessage
'      If PeekMessage(Message, frmMain.hwnd, WM_HOTKEY, WM_HOTKEY, PM_REMOVE) Then
'         For Each ctl In mControlHK
'            If TypeOf ctl Is SmartCommand Then
'               If ctl.hwnd = Message.hwnd Then
'                  ctl.DoClick
'               End If
'            End If
'         Next ctl
'      End If
'      DoEvents
'    Loop
End Sub

Public Sub AddHotKey()
'    Dim ret As Long
'    Dim ctl As control
'    mCancel = False
'    If Not mControlHK Is Nothing Then
'      For Each ctl In mControlHK
'        If TypeOf ctl Is SmartCommand Then
'           If ctl.HotKey > 0 Then
'              Call UnregisterHotKey(ctl.hwnd, &HBFFF&)
'              ret = RegisterHotKey(ctl.hwnd, &HBFFF&, 0, ctl.HotKey)
'           End If
'        End If
'        DoEvents
'      Next ctl
'   End If
End Sub

Public Sub RemoveHotKey()
'   Dim ctl As control
'   mCancel = True
'   If Not mControlHK Is Nothing Then
'      For Each ctl In mControlHK
'         If TypeOf ctl Is SmartCommand Then
'            If ctl.HotKey > 0 Then
'               Call UnregisterHotKey(ctl.hwnd, &HBFFF&)
'            End If
'         End If
'      Next ctl
'   End If
End Sub

Public Property Let control(pControl As Object)
   If Not mControl Is Nothing Then
      Set mControl = Nothing
   End If
   Set mControl = pControl
End Property
Public Function LoadPicture(pDC As Long, pBitmap As IPictureDisp, pWidth As Long, pHeight As Long) As Long
   Dim pPicDC As Long
   
   Dim pBitmaphdc As Long
   Dim pBitmapData As BITMAP
   
   pPicDC = CreateCompatibleDC(pDC)
   pBitmaphdc = SelectObject(pPicDC, pBitmap)
   
   GDIGetObject pBitmap, Len(pBitmapData), pBitmapData
   
   pWidth = pBitmapData.bmWidth
   pHeight = pBitmapData.bmHeight
   
   LoadPicture = pPicDC
   DeleteDC pBitmaphdc
   DeleteObject pBitmap
   
End Function

Public Sub DrawPicture(pDC As Long, pPicDC As Long, pX As Long, pY As Long, pWidth As Long, pHeight As Long)
   Call BitBlt(pDC, pX, pY, pWidth, pHeight, pPicDC, 0, 0, SRCCOPY)
   DeleteDC pPicDC
End Sub

Public Sub DrawTxt(ObjDC As Long, pWidth As Long, pHeight As Long, pText As String, sFont As IFontDisp, sColor As OLE_COLOR, TextAling As AlignmentConstants, Optional DrawVerticle As Boolean = False)
On Error GoTo ErrHandle
   Dim r As RECT
   Dim A As Long
   Dim rettext As String
   Dim vbcrcount As Long
   
   A = SetBkMode(ObjDC, TRANSPARENT)
'   Set frmThaiCut.Font = sFont
'   rettext = modThaiCut.ThaiCut(frmThaiCut.Text1, pText, pWidth * Screen.TwipsPerPixelX)
'   Unload frmThaiCut
   vbcrcount = InStr(1, rettext, vbCr)
   Select Case vbcrcount
      Case 0
         vbcrcount = 2.7
      Case 1
         vbcrcount = 4
      Case 2
         vbcrcount = 4
      Case Else
         vbcrcount = 4
   End Select
   If TextAling = vbCenter Then
      If DrawVerticle Then
         Call SetRect(r, 0, (pHeight - sFont.Size) / (vbcrcount), pWidth, pHeight)
      Else
         Call SetRect(r, 0, (pHeight - sFont.Size) / (vbcrcount), pWidth, pHeight)
      End If
      
      A = SetTextColor(ObjDC, sColor)
      Call DrawText(ObjDC, pText, Len(pText), r, DT_CENTER)
   Else
      A = SetTextColor(ObjDC, sColor)
      If DrawVerticle Then
         Call SetRect(r, 0, (pHeight - sFont.Size) / (vbcrcount), pWidth, pHeight)
      Else
         Call SetRect(r, 0, (pHeight - sFont.Size) / (vbcrcount), pWidth, pHeight)
      End If
      Call DrawText(ObjDC, rettext, Len(rettext), r, DT_CENTER)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "DrawTxt")
'   Err.Raise gErrhandler.LastErrNo, "DrawTxt", gErrhandler.LastErrMsg
End Sub

Function CreateMyFont(nFont As IFontDisp, nDegrees As Long) As Long
    CreateMyFont = CreateFont(-MulDiv(nFont.Size, GetDeviceCaps(GetDC(0), LOGPIXELSY), 72), 0, nDegrees * 10, nFont.Bold, 400, nFont.Italic, nFont.Underline, nFont.Size, DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, PROOF_QUALITY, DEFAULT_PITCH, nFont.Name)
End Function

Public Function TopBarWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
   Dim i As Long
   Dim pForm As Form
   For i = 1 To gFormHwnd.Count
      If gFormHwnd.Item(i) = hwnd Then
         Set pForm = gFormColl.Item(i)
         TopBarWindowProc = CallWindowProc(gPrevProc, hwnd, uMsg, wParam, lParam)
         If uMsg = WM_PAINT Then
            Call pForm.DrawTopBar
         End If
      End If
   Next i
End Function

Public Function TabWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
   Dim i As Long
   Dim j As Long
   Dim ctl As control
   Dim pColl As Collection
   Dim pHwnd As Collection
   
  If Not gConColl Is Nothing And Not gConHwnd Is Nothing Then
      For j = 1 To gConColl.Count
         Set pColl = gConColl.Item(j)
         Set pHwnd = gConHwnd.Item(j)
         For i = 1 To pColl.Count
            If Not gTerminate Then
               If pHwnd.Item(i) = hwnd Then
                  Set ctl = pColl.Item(i)
                  TabWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
                  If uMsg = WM_PAINT Then
                     Call ctl.DrawImageSelect(i - 1, ctl.Selected(i - 1))
                  End If
               End If
            End If
         Next i
      Next j
   End If
   Set pColl = Nothing
   Set pHwnd = Nothing
   
End Function

Public Sub ReCreateCollection(pCollection As Collection)
   If Not pCollection Is Nothing Then
      Set pCollection = Nothing
      Set pCollection = New Collection
   End If
End Sub
Public Function CalendarWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
'On Error GoTo ErrHandle
'   Dim ctl As control
'   Dim i As Long
'   If Not gCmdColl Is Nothing Then
'      For i = 1 To gCmdColl.Count
'         If Not gTerminate Then
'            If gCmdHwnd.Item(i) = hwnd Then
'               Set ctl = gCmdColl.Item(i)
'               CalendarWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
'               If uMsg = WM_PAINT Then
'                  If Not frmCalendar Is Nothing Then
'                     Call ctl.DrawImageB(hwnd)
'                  End If
'               End If
'            End If
'         End If
'      Next
'   End If
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "CommandWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "CommandWindowProc", gErrhandler.LastErrMsg
End Function

Public Function FCalendarWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
On Error GoTo ErrHandle
   Dim ctl As control
   Dim i As Long
   If Not gFCmdColl Is Nothing Then
      For i = 1 To gFCmdColl.Count
         If Not gTerminate Then
            If gFCmdHwnd.Item(i) = hwnd Then
               Set ctl = gFCmdColl.Item(i)
               FCalendarWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
               If uMsg = WM_PAINT Then
                  Call ctl.DrawImageB(hwnd)
               End If
            End If
         End If
      Next
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "FCalendarWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "FCalendarWindowProc", gErrhandler.LastErrMsg
End Function

Public Function CommandWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
'On Error GoTo ErrHandle
'   Dim ctl As control
'   Dim i As Long
'   If Not gCmdColl Is Nothing Then
'      For i = 1 To gCmdColl.Count
'         If Not gTerminate Then
'            If gCmdHwnd.Item(i) = hwnd Then
'               Set ctl = gCmdColl.Item(i)
'               CommandWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
'               If uMsg = WM_PAINT Then
'                  If TypeOf ctl Is SmartCommand Then
'                     Call ctl.DrawImageB(hwnd)
'                  End If
'               End If
'            End If
'         End If
'      Next
'   End If
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "CommandWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "CommandWindowProc", gErrhandler.LastErrMsg
End Function

Public Function LookUpWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
On Error GoTo ErrHandle
   Dim ctl As control
   Dim i As Long
   If Not gCmdColl Is Nothing Then
      For i = 1 To gCmdColl.Count
         If Not gTerminate Then
            If gCmdHwnd.Item(i) = hwnd Then
               Set ctl = gCmdColl.Item(i)
               LookUpWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
               If uMsg = WM_PAINT Then
                  Call ctl.DrawImageB(hwnd)
               End If
            End If
         End If
      Next
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "LookUpWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "LookUpWindowProc", gErrhandler.LastErrMsg
End Function

Public Function FLookUpWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
On Error GoTo ErrHandle
   Dim ctl As control
   Dim i As Long
   If Not gFCmdColl Is Nothing Then
      For i = 1 To gFCmdColl.Count
         If Not gTerminate Then
            If gFCmdHwnd.Item(i) = hwnd Then
               Set ctl = gFCmdColl.Item(i)
               FLookUpWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
               If uMsg = WM_PAINT Then
                  Call ctl.DrawImageB(hwnd)
               End If
            End If
         End If
      Next
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "FLookUpWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "FLookUpWindowProc", gErrhandler.LastErrMsg
End Function

Public Function ComboWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
On Error GoTo ErrHandle
   Dim ctl As control
   Dim i As Long
   If Not gCmdColl Is Nothing Then
      For i = 1 To gCmdColl.Count
         If Not gTerminate Then
            If gCmdHwnd.Item(i) = hwnd Then
               Set ctl = gCmdColl.Item(i)
               ComboWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
               If uMsg = WM_PAINT Then
                  Call ctl.DrawImageB(hwnd)
               End If
            End If
         End If
      Next
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ComboWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "ComboWindowProc", gErrhandler.LastErrMsg
End Function

Public Function FComboWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
On Error GoTo ErrHandle
   Dim ctl As control
   Dim i As Long
   If Not gFCmdColl Is Nothing Then
      For i = 1 To gFCmdColl.Count
         If Not gTerminate Then
            If gFCmdHwnd.Item(i) = hwnd Then
               Set ctl = gFCmdColl.Item(i)
               FComboWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
               If uMsg = WM_PAINT Then
                  Call ctl.DrawImageB(hwnd)
               End If
            End If
         End If
      Next
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "FComboWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "FComboWindowProc", gErrhandler.LastErrMsg
End Function

Public Function FCommandWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
On Error GoTo ErrHandle
   Dim ctl As control
   Dim i As Long
   If Not gFObjColl Is Nothing Then
      For i = 1 To gFObjColl.Count
         If Not gTerminate Then
            If gFObjHwnd.Item(i) = hwnd Then
               Set ctl = gFObjColl.Item(i)
               FCommandWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
               If uMsg = WM_PAINT Then
                  Call ctl.DrawImageB(hwnd)
               End If
            End If
         End If
      Next
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "FCommandWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "FCommandWindowProc", gErrhandler.LastErrMsg
End Function

Public Function F2CommandWindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
On Error GoTo ErrHandle
   Dim ctl As control
   Dim i As Long
   If Not gF2CmdColl Is Nothing Then
      For i = 1 To gF2CmdColl.Count
         If Not gTerminate Then
            If gF2CmdHwnd.Item(i) = hwnd Then
               Set ctl = gF2CmdColl.Item(i)
               F2CommandWindowProc = CallWindowProc(ctl.PrevProc, hwnd, uMsg, wParam, lParam)
               If uMsg = WM_PAINT Then
                  Call ctl.DrawImageB(hwnd)
               End If
            End If
         End If
      Next
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "F2CommandWindowProc")
'   Err.Raise gErrhandler.LastErrNo, "F2CommandWindowProc", gErrhandler.LastErrMsg
End Function

Public Function GetResBitmapInfo(ByVal ResID As Long, Optional Width As Long, Optional Height As Long, Optional pic As Picture, Optional hbmp As Long) As Boolean
   On Error Resume Next
   Dim bm As BITMAP
   
   If ResID > 0 Then
      Set pic = LoadResPicture(ResID, vbResBitmap)
      If Not pic Is Nothing Then
         Call GetObject(pic, Len(bm), bm)
         Width = bm.bmWidth
         Height = bm.bmHeight
         hbmp = pic.Handle
         GetResBitmapInfo = True
      End If
   End If
End Function

Public Sub SetRoundConner(ByVal hwnd As Long, ByVal ConnerWidth As Long, ByVal ConnerHeight As Long)
   Const FUNC_NAME = "SetRoundConner"
   Dim hRgn As Long
   Dim rc As RECT
   Dim r As Long
   
1  r = GetWindowRect(hwnd, rc)
   If r = 0 Then
      Err.Raise vbObjectError, , "Line 1 API GetWindowRect failed:" & Err.LastDllError
   End If
2  hRgn = CreateRoundRectRgn(0, 0, rc.Right - rc.Left + 1, rc.Bottom - rc.Top + 1, ConnerWidth, ConnerHeight)
   If hRgn = 0 Then
      Err.Raise vbObjectError, , "Line 2 API CreateRoundRectRgn failed:" & Err.LastDllError
   End If
3  r = SetWindowRgn(hwnd, hRgn, 1)
   If r = 0 Then
      Err.Raise vbObjectError, , "Line 3 API SetWindowRgn failed:" & Err.LastDllError
   End If
End Sub

Sub PaintClipPicture(ByVal hbmp As Long, ByVal index As Long, ByVal col As Long, ByVal Row As Long, ByVal BackgroundStyle As fxBackgroundStyleConst, ByVal hdc As Long, ByVal hwnd As Long, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long, Optional ByVal fInvalidate As Boolean = True)
   On Error Resume Next
   Dim ClipLeft As Long
   Dim ClipTop As Long
   Dim ClipWidth As Long
   Dim ClipHeight As Long
   Dim bm As BITMAP
   Dim rc As RECT
   Dim hdcMem As Long
   Dim hbmpOld As Long
   Dim hBrush As Long
   Dim rop As Long
   Dim c As Long
   Dim x As Long
   Dim y As Long
   
   rc.Top = Top
   rc.Left = Left
   rc.Right = Left + Width
   rc.Bottom = Top + Height
   
   If hbmp = 0 Then
      c = GetBkColor(hdc)
      hBrush = CreateSolidBrush(c)
      Call FillRect(hdc, rc, hBrush)
      Call InvalidateRect(hwnd, rc, 0)
      Call DeleteObject(hBrush)
      Exit Sub
   End If
   
   Call GetObject(hbmp, Len(bm), bm)
   If bm.bmWidth <= 0 Then Exit Sub
   If bm.bmHeight <= 0 Then Exit Sub
   ClipWidth = bm.bmWidth \ col
   ClipHeight = bm.bmHeight \ Row
   ClipLeft = ((index - 1) Mod col) * ClipWidth
   ClipTop = ((index - 1) \ col) * ClipHeight
   
   hdcMem = CreateCompatibleDC(hdc)
   hbmpOld = SelectObject(hdcMem, hbmp)
   
   Select Case BackgroundStyle And &H100
      Case 0
         rop = vbSrcCopy
      Case fxAndBackgroundStyle
         rop = vbSrcAnd
   End Select
   
   Select Case BackgroundStyle And &HFF
      Case fxBitBltBackgroundStyle
         Call BitBlt(hdc, Left, Top, rc.Right, rc.Bottom, hdcMem, 0, 0, rop)
         
      Case fxStretchBackgroundStyle
         Call StretchBlt(hdc, Left, Top, Width, Height, hdcMem, ClipLeft, ClipTop, ClipWidth, ClipHeight, rop)
         
      Case fxCenterBackgroundStyle
         x = (Width - bm.bmWidth) \ 2
         y = (Height - bm.bmHeight) \ 2
         Call BitBlt(hdc, x, y, x + bm.bmWidth, bm.bmHeight, hdcMem, 0, 0, rop)
         
      Case fxTiledBackgroundStyle
         For y = Top To rc.Bottom Step bm.bmHeight
            For x = Left To rc.Right Step bm.bmWidth
               Call BitBlt(hdc, x, y, bm.bmWidth, bm.bmHeight, hdcMem, 0, 0, rop)
            Next
         Next
         
      Case fxFormBackgroundStyle
         bm.bmWidth = bm.bmWidth \ 3
         bm.bmHeight = bm.bmHeight \ 3
         For y = bm.bmHeight To rc.Bottom - bm.bmHeight Step bm.bmHeight
            For x = bm.bmWidth To rc.Right - bm.bmWidth Step bm.bmWidth
               Call BitBlt(hdc, x, y, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth, bm.bmHeight, rop)
            Next x
         Next y
         For y = bm.bmHeight To rc.Bottom - bm.bmHeight Step bm.bmHeight
            Call BitBlt(hdc, 0, y, bm.bmWidth, bm.bmHeight, hdcMem, 0, bm.bmHeight, rop)
            Call BitBlt(hdc, rc.Right - bm.bmWidth, y, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth + bm.bmWidth, bm.bmHeight, rop)
         Next y
         For x = bm.bmWidth To rc.Right - bm.bmWidth Step bm.bmWidth
            Call BitBlt(hdc, x, 0, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth, 0, rop)
            Call BitBlt(hdc, x, rc.Bottom - bm.bmHeight, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth, bm.bmHeight + bm.bmHeight, rop)
         Next x
         Call BitBlt(hdc, 0, 0, bm.bmWidth, bm.bmHeight, hdcMem, 0, 0, rop)
         Call BitBlt(hdc, rc.Right - bm.bmWidth, 0, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth + bm.bmWidth, 0, rop)
         Call BitBlt(hdc, 0, rc.Bottom - bm.bmHeight, bm.bmWidth, bm.bmHeight, hdcMem, 0, bm.bmHeight + bm.bmHeight, rop)
         Call BitBlt(hdc, rc.Right - bm.bmWidth, rc.Bottom - bm.bmHeight, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth + bm.bmWidth, bm.bmHeight + bm.bmHeight, rop)
   End Select
   
   Call SelectObject(hdcMem, hbmpOld)
   Call DeleteDC(hdcMem)
   
   If fInvalidate Then
      Call InvalidateRect(hwnd, rc, 0)
   End If
End Sub

Sub PaintBackground(ByVal hbmp As Long, ByVal BackgroundStyle As fxBackgroundStyleConst, ByVal hdc As Long, ByVal hwnd As Long, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long, Optional ByVal fInvalidate As Boolean = True)
   On Error Resume Next
   Dim bm As BITMAP
   Dim rc As RECT
   Dim hdcMem As Long
   Dim hbmpOld As Long
   Dim hBrush As Long
   Dim rop As Long
   Dim c As Long
   Dim x As Long
   Dim y As Long
   
   rc.Top = Top
   rc.Left = Left
   rc.Right = Left + Width
   rc.Bottom = Top + Height
   
   If hbmp = 0 Then
      c = GetBkColor(hdc)
      hBrush = CreateSolidBrush(c)
      Call FillRect(hdc, rc, hBrush)
      Call InvalidateRect(hwnd, rc, 0)
      Call DeleteObject(hBrush)
      Exit Sub
   End If
   
   Call GetObject(hbmp, Len(bm), bm)
   If bm.bmWidth <= 0 Then Exit Sub
   If bm.bmHeight <= 0 Then Exit Sub
   
   hdcMem = CreateCompatibleDC(hdc)
   hbmpOld = SelectObject(hdcMem, hbmp)
   
   Select Case BackgroundStyle And &H100
      Case 0
         rop = vbSrcCopy
      Case fxAndBackgroundStyle
         rop = vbSrcAnd
   End Select
   
   Select Case BackgroundStyle And &HFF
      Case fxBitBltBackgroundStyle
         Call BitBlt(hdc, Left, Top, rc.Right, rc.Bottom, hdcMem, 0, 0, rop)
         
      Case fxStretchBackgroundStyle
         Call StretchBlt(hdc, Left, Top, Width, Height, hdcMem, 0, 0, bm.bmWidth, bm.bmHeight, rop)
         
      Case fxCenterBackgroundStyle
         x = (Width - bm.bmWidth) \ 2
         y = (Height - bm.bmHeight) \ 2
         Call BitBlt(hdc, x, y, x + bm.bmWidth, bm.bmHeight, hdcMem, 0, 0, rop)
         
      Case fxTiledBackgroundStyle
         For y = Top To rc.Bottom Step bm.bmHeight
            For x = Left To rc.Right Step bm.bmWidth
               Call BitBlt(hdc, x, y, bm.bmWidth, bm.bmHeight, hdcMem, 0, 0, rop)
            Next
         Next
         
      Case fxFormBackgroundStyle
         bm.bmWidth = bm.bmWidth \ 3
         bm.bmHeight = bm.bmHeight \ 3
         For y = bm.bmHeight To rc.Bottom - bm.bmHeight Step bm.bmHeight
            For x = bm.bmWidth To rc.Right - bm.bmWidth Step bm.bmWidth
               Call BitBlt(hdc, x, y, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth, bm.bmHeight, rop)
            Next x
         Next y
         For y = bm.bmHeight To rc.Bottom - bm.bmHeight Step bm.bmHeight
            Call BitBlt(hdc, 0, y, bm.bmWidth, bm.bmHeight, hdcMem, 0, bm.bmHeight, rop)
            Call BitBlt(hdc, rc.Right - bm.bmWidth, y, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth + bm.bmWidth, bm.bmHeight, rop)
         Next y
         For x = bm.bmWidth To rc.Right - bm.bmWidth Step bm.bmWidth
            Call BitBlt(hdc, x, 0, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth, 0, rop)
            Call BitBlt(hdc, x, rc.Bottom - bm.bmHeight, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth, bm.bmHeight + bm.bmHeight, rop)
         Next x
         Call BitBlt(hdc, 0, 0, bm.bmWidth, bm.bmHeight, hdcMem, 0, 0, rop)
         Call BitBlt(hdc, rc.Right - bm.bmWidth, 0, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth + bm.bmWidth, 0, rop)
         Call BitBlt(hdc, 0, rc.Bottom - bm.bmHeight, bm.bmWidth, bm.bmHeight, hdcMem, 0, bm.bmHeight + bm.bmHeight, rop)
         Call BitBlt(hdc, rc.Right - bm.bmWidth, rc.Bottom - bm.bmHeight, bm.bmWidth, bm.bmHeight, hdcMem, bm.bmWidth + bm.bmWidth, bm.bmHeight + bm.bmHeight, rop)
         
   End Select
   
   Call SelectObject(hdcMem, hbmpOld)
   Call DeleteDC(hdcMem)
   
   If fInvalidate Then
      Call InvalidateRect(hwnd, rc, 0)
   End If
End Sub

Sub Invalidate(ByVal hwnd As Long, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long)
   On Error Resume Next
   Dim rc As RECT
   rc.Top = Top
   rc.Left = Left
   rc.Right = Left + Width
   rc.Bottom = Top + Height
   Call InvalidateRect(hwnd, rc, 0)
End Sub

Sub SetAlwaysOnTop(ByVal hwnd As Long)
   Call SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
End Sub

Sub ResetAlwaysOnTop(ByVal hwnd As Long)
   Call SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
End Sub

Public Sub ShowWait()
'On Error GoTo ErrHandle
'   If gShowWait Then
'      Exit Sub
'   End If
'   gShowWait = True
'   Screen.MousePointer = vbHourglass
''   Load frmWait
'   frmMain.Enabled = False
'   Set frmWait.mForm = frmMain
'   frmWait.ShowWait
'   frmWait.Show
'Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ShowWait")
'   Err.Raise gErrhandler.LastErrNo, "ShowWait", gErrhandler.LastErrMsg
End Sub

Public Sub HideWait()
'On Error Resume Next
'   If Not gShowWait Then
'      Exit Sub
'   End If
'   gShowWait = False
'   frmWait.HideWait
'   Screen.MousePointer = vbDefault
End Sub

Public Function CheckSetHookYet(pColl As Collection, pHwnd As Long) As Boolean
   Dim i As Long
   CheckSetHookYet = False
   For i = 1 To pColl.Count
      If pColl.Item(i) = pHwnd Then
         CheckSetHookYet = True
      End If
   Next i
End Function

Public Sub FillRectColor(ByVal hdc As Long, ByVal crColor As Long, ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long)
Dim pRect As RECT
Dim hBrush As Long
Dim hOldBrush As Long
   pRect.Left = x1
   pRect.Top = y1
   pRect.Right = x2
   pRect.Bottom = y2
   hBrush = CreateSolidBrush(crColor)
   hOldBrush = SelectObject(hdc, hBrush)
   Call FillRect(hdc, pRect, hBrush)
   Call SelectObject(hdc, hOldBrush)
   Call DeleteObject(hBrush)
End Sub

