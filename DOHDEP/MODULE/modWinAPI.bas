Attribute VB_Name = "modWinAPI"
Option Explicit

Public Declare Function AdjustTokenPrivileges Lib "advapi32.dll" (ByVal TokenHandle As Long, ByVal DisableAllPriv As Long, NewState As TOKEN_PRIVILEGES, ByVal BufferLength As Long, PreviousState As TOKEN_PRIVILEGES, ReturnLength As Long) As Long 'NT
Public Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xsrc As Long, ByVal ysrc As Long, ByVal dwRop As Long) As Long
Public Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function ChangeDisplaySettings Lib "user32" Alias "ChangeDisplaySettingsA" (lpDevMode As Any, ByVal dwFlags As Long) As Long
Public Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Public Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal pv As Long)
Public Declare Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal x3 As Long, ByVal Y3 As Long) As Long
Public Declare Function DeleteMenu Lib "user32" (ByVal hMenu As Long, ByVal nPosition As Long, ByVal wFlags As Long) As Long
Public Declare Function EnumDisplaySettings Lib "user32" Alias "EnumDisplaySettingsA" (ByVal lpszDeviceName As Long, ByVal iModeNum As Long, lpDevMode As Any) As Boolean
Public Declare Function ExitWindowsEx Lib "user32" (ByVal uFlags As Long, ByVal dwReserved As Long) As Long
Public Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Public Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long
Public Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
Public Declare Function GetCurrentProcess Lib "kernel32" () As Long 'NT
Public Declare Function GetDesktopWindow Lib "user32" () As Long
Public Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Public Declare Function GetLastError Lib "kernel32" () As Long
Public Declare Function GetObject Lib "gdi32" Alias "GetObjectA" (ByVal hObject As Long, ByVal nCount As Long, lpObject As Any) As Long
Public Declare Function GetShortPathName Lib "kernel32" Alias "GetShortPathNameA" (ByVal lpszLongPath As String, ByVal lpszShortPath As String, ByVal cchBuffer As Long) As Long
Public Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
Public Declare Function GetSystemMenu Lib "user32" (ByVal hWnd As Long, ByVal bRevert As Long) As Long
Public Declare Function GetTempFileName Lib "kernel32" Alias "GetTempFileNameA" (ByVal lpszPath As String, ByVal lpPrefixString As String, ByVal wUnique As Long, ByVal lpmTempFilename As String) As Long
Public Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
Public Declare Function GetTickCount Lib "kernel32" () As Long
Public Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpBuffer As String, nSize As Long) As Long
Public Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As OSVERSIONINFO) As Long
Public Declare Function GetWindowDC Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Public Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long
Public Declare Function HideCaret Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function LookupPrivilegeValue Lib "advapi32.dll" Alias "LookupPrivilegeValueA" (ByVal lpSystemName As Any, ByVal lpName As String, lpUid As LUID) As Long 'NT
Public Declare Function OleCreatePictureIndirect Lib "oleaut32.dll" (pDicDesc As TypeIcon, riid As CLSID, ByVal fown As Long, lpUnk As Object) As Long
Public Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Public Declare Function OpenProcessToken Lib "advapi32.dll" (ByVal ProcessHandle As Long, ByVal DesiredAccess As Long, TokenHandle As Long) As Long 'NT
Public Declare Function RedrawWindow Lib "user32" (ByVal hWnd As Long, lprcUpdate As RECT, ByVal hrgnUpdate As Long, ByVal fuRedraw As Long) As Long
Public Declare Function ReleaseCapture Lib "user32" () As Long
Public Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hdc As Long) As Long
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Long) As Long
Public Declare Function SendMessageAny Lib "user32" Alias "SendMessageA2" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Public Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Public Declare Function SetWindowRgn Lib "user32" (ByVal hWnd As Long, ByVal hRgn As Long, ByVal bRedraw As Boolean) As Long
Public Declare Function SHBrowseForFolder Lib "shell32.dll" Alias "SHBrowseForFolderA" (lpBrowseInfo As BROWSEINFO) As Long
Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Public Declare Function Shell_NotifyIcon Lib "shell32" Alias "Shell_NotifyIconA" (ByVal dwMessage As Long, pnid As NOTIFYICONDATA) As Boolean
Public Declare Function SHGetFileInfo Lib "shell32.dll" Alias "SHGetFileInfoA" (ByVal pszPath As String, ByVal dwFileAttributes As Long, psfi As SHFILEINFO, ByVal cbFileInfo As Long, ByVal uFlags As Long) As Long
Public Declare Function SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDListA" (ByVal pidl As Long, ByVal pszPath As String) As Long
Public Declare Function ShowCursor Lib "user32" (ByVal bShow As Long) As Long
Public Declare Function UpdateWindow Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Public Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Declare Function ShowScrollBar Lib "user32" (ByVal hWnd As Long, ByVal wBar As Long, ByVal bShow As Long) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hdc As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long
Public Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Public Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Public Declare Function GDIGetObject Lib "gdi32" Alias "GetObjectA" (ByVal hObject As Long, ByVal nCount As Long, lpObject As Any) As Long

Public Const BITSPIXEL As Long = 12
Public Const BIF_RETURNONLYFSDIRS = &H1
Public Const BIF_DONTGOBELOWDOMAIN = &H2
Public Const BIF_STATUSTEXT = &H4
Public Const BIF_RETURNFSANCESTORS = &H8
Public Const BIF_BROWSEFORCOMPUTER = &H1000
Public Const BIF_BROWSEFORPRINTER = &H2000

Public Const CB_SETDROPPEDWIDTH As Long = &H160
Public Const CCDEVICENAME As Long = 32
Public Const CCFORMNAME As Long = 32
Public Const CDS_UPDATEREGISTRY = &H1
Public Const CDS_TEST = &H4
Public Const CDS_GLOBAL As Long = &H8
Public Const CDS_SET_PRIMARY As Long = &H10
Public Const CDS_NORESET As Long = &H10000000
Public Const CDS_SETRECT As Long = &H20000000
Public Const CDS_RESET As Long = &H40000000
Public Const CDS_FORCE As Long = &H80000000


Public Const DISP_CHANGE_SUCCESSFUL = 0
Public Const DISP_CHANGE_RESTART = 1
Public Const DISP_CHANGE_FAILED = -1
Public Const DISP_CHANGE_BADMODE = -2
Public Const DISP_CHANGE_NOTUPDATED = -3
Public Const DISP_CHANGE_BADFLAGS = -4
Public Const DISP_CHANGE_BADPARAM = -5
Public Const DM_GRAYSCALE As Long = &H1
Public Const DM_INTERLACED As Long = &H2
Public Const DM_BITSPERPEL As Long = &H40000
Public Const DM_PELSWIDTH As Long = &H80000
Public Const DM_PELSHEIGHT As Long = &H100000
Public Const DM_DISPLAYFLAGS As Long = &H200000

Public Const EC_LEFTMARGIN = &H1
Public Const EC_RIGHTMARGIN = &H2
Public Const EM_CHARFROMPOS = &HD7
Public Const EM_GETLINECOUNT = &HBA
Public Const EM_GETRECT = &HB2
Public Const EM_LINEFROMCHAR = &HC9
Public Const EM_LINEINDEX = &HBB
Public Const EM_SETTABSTOPS = &HCB
Public Const EM_SETMARGINS = &HD3

Public Const ERROR_NOT_ALL_ASSIGNED = 1300 'NT
Public Const ES_UPPERCASE = &H8&
Public Const ES_NUMBER = &H2000&
Public Const EWX_LOGOFF = 0
Public Const EWX_SHUTDOWN = 1
Public Const EWX_REBOOT = 2
Public Const EWX_FORCE = 4

Public Const GWL_WNDPROC = (-4)
Public Const GWL_STYLE = (-16)

Public Const HDS_BUTTONS = &H2
Public Const HORZRES As Long = 8
Public Const HWND_BROADCAST = &HFFFF&
Public Const HWND_BOTTOM = 1
Public Const HWND_TOP = 0
Public Const HWND_NOTOPMOST = -2
Public Const HWND_TOPMOST = -1

Private Const INFINITE = -1&

Public Const LB_SETTABSTOPS As Long = &H192
Public Const LOGPIXELSX As Long = 88
Public Const LOGPIXELSY As Long = 90
Public Const LP_HT_CAPTION = 2
Public Const LVM_FIRST = &H1000
Public Const LVM_GETHEADER = (LVM_FIRST + 31)

Public Const MAX_COMPUTERNAME_LENGTH As Long = 15&
Public Const MF_BYPOSITION = &H400&

Public Const NIM_ADD = &H0
Public Const NIM_MODIFY = &H1
Public Const NIM_DELETE = &H2
Public Const NIF_MESSAGE = &H1
Public Const NIF_ICON = &H2
Public Const NIF_TIP = &H4

Public Const SE_PRIVILEGE_ENABLED = 2 'NT
Public Const SPI_SETNONCLIENTMETRICS = 42
Public Const SHGFI_ICON = &H100
Public Const SHGFI_LARGEICON = &H0
Public Const SHGFI_SMALLICON = &H1
Public Const SM_CYCAPTION = 4
Public Const SM_CYMENU = 15
Public Const SRCAND = &H8800C6
Public Const SRCCOPY = &HCC0020
Public Const SW_SHOW = 1
Public Const SW_SHOWNORMAL = 1
Public Const SW_SHOWMAXIMIZED = 3
Public Const SW_SHOWMINIMIZED = 2
Public Const SW_SHOWDEFAULT = 10
Public Const SWP_FRAMECHANGED = &H20        '  The frame changed: send WM_NCCALCSIZE
Public Const SWP_DRAWFRAME = SWP_FRAMECHANGED
Public Const SWP_HIDEWINDOW = &H80
Public Const SWP_NOACTIVATE = &H10
Public Const SWP_NOCOPYBITS = &H100
Public Const SWP_NOMOVE = &H2
Public Const SWP_NOOWNERZORDER = &H200      '  Don't do owner Z ordering
Public Const SWP_NOREDRAW = &H8
Public Const SWP_NOREPOSITION = SWP_NOOWNERZORDER
Public Const SWP_NOSIZE = &H1
Public Const SWP_NOZORDER = &H4
Public Const SWP_SHOWWINDOW = &H40
Private Const SYNCHRONIZE = &H100000


Public Const TOKEN_QUERY = &H8 'NT
Public Const TOKEN_ADJUST_PRIVILEGES = &H20 'NT

Public Const VERTRES As Long = 10
Public Const VER_PLATFORM_WIN32s = 0
Public Const VER_PLATFORM_WIN32_WINDOWS = 1
Public Const VER_PLATFORM_WIN32_NT = 2

Public Const WM_DISPLAYCHANGE = &H7E&
Public Const WM_PAINT = &HF
Public Const WM_RESERVED = &H100E
Public Const WM_USER = &H400
Public Const WM_LBUTTONDBLCLK = &H203
Public Const WM_RBUTTONUP = &H205
Public Const WM_MOUSEMOVE = &H200
Public Const WM_NCLBUTTONDOWN = &HA1
Public Const WS_SYSMENU = &H80000


Public Type BITMAP
    bmType As Long
    bmWidth As Long
    bmHeight As Long
    bmWidthBytes As Long
    bmPlanes As Integer
    bmBitsPixel As Integer
    bmBits As Long
End Type

Public Type BROWSEINFO
   hOwner           As Long
   pidlRoot         As Long
   pszDisplayName   As String
   lpszTitle        As String
   ulFlags          As Long
   lpfn             As Long
   lParam           As Long
   iImage           As Long
End Type

Public Type CLSID
    id(16) As Byte
End Type


Public Type DEVMODE
   dmDeviceName      As String * CCDEVICENAME
   dmSpecVersion     As Integer
   dmDriverVersion   As Integer
   dmSize            As Integer
   dmDriverExtra     As Integer
   dmFields          As Long
   dmOrientation     As Integer
   dmPaperSize       As Integer
   dmPaperLength     As Integer
   dmPaperWidth      As Integer
   dmScale           As Integer
   dmCopies          As Integer
   dmDefaultSource   As Integer
   dmPrintQuality    As Integer
   dmColor           As Integer
   dmDuplex          As Integer
   dmYResolution     As Integer
   dmTTOption        As Integer
   dmCollate         As Integer
   dmFormName        As String * CCFORMNAME
   dmUnusedPadding   As Integer
   dmBitsPerPel      As Integer
   dmPelsWidth       As Long
   dmPelsHeight      As Long
   dmDisplayFlags    As Long
   dmDisplayFrequency As Long
End Type

Private Type LUID
    lowpart As Long
    highpart As Long
End Type

Private Type LUID_AND_ATTRIBUTES
    pLuid As LUID
    Attributes As Long
End Type


Public Type NOTIFYICONDATA
    cbSize As Long
    hWnd As Long
    uId As Long
    uFlags As Long
    ucallbackMessage As Long
    hIcon As Long
    szTip As String * 64
End Type


Private Type OSVERSIONINFO
    dwOSVersionInfoSize As Long
    dwMajorVersion      As Long
    dwMinorVersion      As Long
    dwBuildNumber       As Long
    dwPlatformId        As Long
    szCSDVersion        As String * 128
End Type

Public Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Type SHFILEINFO
    hIcon As Long                      '  out: icon
    iIcon As Long                      '  out: icon index
    dwAttributes As Long               '  out: SFGAO_ flags
    szDisplayName As String * 260      '  out: display name (or path)
    szTypeName As String * 80          '  out: type name
End Type


Private Type TOKEN_PRIVILEGES
    PrivilegeCount As Long
    Privileges As LUID_AND_ATTRIBUTES
End Type

Public Type TypeIcon
    cbSize As Long
    picType As PictureTypeConstants
    hIcon As Long
End Type


'######################################################'
'Enum mapping
Public Enum API_DisplayChangeResult
   dspBadParam = -5
   dbsBadFlags = -4
   dspNotUpdate = -3
   dspBadMode = -2
   dspFail = -1
   dspSuccessfull = 0
   dspRestart = 1
End Enum

Public Enum API_WindowVersion
   wvWin32s = 0
   wvWin32Windows = 1
   wvWinN32NT = 2
End Enum

Public Enum API_ShutdownMode
   smLogOff = 0
   smShutdown = 1
   smReboot = 2
   smForce = 4
End Enum

Public Enum ShowWindowMode
   swShowNormal = 1
   swShowMinimized = 2
   swShowMaximized = 3
   swShowDefault = 10
End Enum

Private m_sErr As String

Public Function FILE_CreateTempFile(ByVal DirName As String, ByVal Prefix As String) As String
On Error Resume Next
Const BUFFSIZE = 256
Dim Buff As String * BUFFSIZE
Dim i As Long

   Call GetTempFileName(DirName, Prefix, 0, Buff)
   If Err.Number > 0 Then
      m_sErr = Err.LastDllError
      Exit Function
   End If
   i = InStr(Buff, vbNullChar)
   If i > 0 Then
      FILE_CreateTempFile = Left$(Buff, i - 1)
   Else
      FILE_CreateTempFile = Buff
   End If
End Function

Public Function FILE_GetShortPathName(ByVal LongPathName As String) As String
On Error Resume Next
Dim s As String
Dim n As Long
Dim r As Long
   FILE_GetShortPathName = ""
   n = Len(LongPathName)
   If n > 0 Then
      s = Space$(n)
      Err.Clear
      r = GetShortPathName(LongPathName, s, n)
      If Err.Number > 0 Then
         m_sErr = Err.LastDllError
         Exit Function
      End If
      If r > 0 Then
         FILE_GetShortPathName = Left$(s, r)
      Else
         FILE_GetShortPathName = LongPathName
      End If
   End If
End Function

Public Function FILE_GetSysDir() As String
Const BUFFSIZE = 256
Dim Buff As String * BUFFSIZE
Dim i As Long
   
   i = GetSystemDirectory(Buff, BUFFSIZE)
   If i > 0 Then
      FILE_GetSysDir = Left$(Buff, i)
   End If
End Function


Public Function FILE_GetTempDir() As String
   Const BUFFSIZE = 256
   Dim Buff As String * BUFFSIZE
   Dim i As Long
   
   i = GetTempPath(BUFFSIZE, Buff)
   If i > 0 Then
      FILE_GetTempDir = Left$(Buff, i)
   End If
End Function


Public Function FILE_GetWinDir() As String
   Const BUFFSIZE = 256
   Dim Buff As String * BUFFSIZE
   Dim i As Long
   
   i = GetWindowsDirectory(Buff, BUFFSIZE)
   If i > 0 Then
      FILE_GetWinDir = Left$(Buff, i)
   End If
End Function

Function FILE_OpenFileByDefaultApp(ByVal PathName As String, ByVal pShowMode As ShowWindowMode) As Boolean
On Error Resume Next
Dim hwndDesktop As Long
Dim r As Long
   
   Err.Clear
   hwndDesktop = GetDesktopWindow()
   If Err.Number > 0 Then
      m_sErr = Err.LastDllError
      Exit Function
   End If

   Err.Clear
   r = ShellExecute(hwndDesktop, "open", PathName, "", "", pShowMode)
   If Err.Number > 0 Then
      m_sErr = Err.LastDllError
      Exit Function
   End If

   If r <= 31 Then
      FILE_OpenFileByDefaultApp = False
   Else
      FILE_OpenFileByDefaultApp = True
   End If
End Function


Public Sub Form_Move(frm As Form)
Dim rc As Long
    rc = ReleaseCapture
    rc = SendMessage(frm.hWnd, WM_NCLBUTTONDOWN, LP_HT_CAPTION, ByVal 0&)
End Sub

Public Sub FORM_SetAllwayOnTop(ByVal hWnd As Long)
   Call SetWindowPos(hWnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
End Sub

Public Sub FORM_ResetAllwayOnTop(ByVal hWnd As Long)
   Call SetWindowPos(hWnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
End Sub

Public Sub Form_ShowTaskIcon(ByVal FormHwnd)
On Error GoTo 0
   Dim lStyle  As Long
   lStyle = GetWindowLong(FormHwnd, GWL_STYLE) Or WS_SYSMENU
   SetWindowLong FormHwnd, GWL_STYLE, lStyle
End Sub

Public Property Get LastErrorMsg() As String
   LastErrorMsg = m_sErr
End Property

Public Function SCR_SetResolution(ByVal XRes As Long, ByVal YRes As Long, Optional ByVal BitPerPixel As Integer = -1) As API_DisplayChangeResult
Dim lResult  As Long
Dim DevM    As DEVMODE
Dim iAns    As Integer

   '
   ' Retrieve info about the current graphics mode
   ' on the current display device.
   '
   lResult = EnumDisplaySettings(0, 0, DevM)
   '
   ' Set the new resolution. Don't change the color
   ' depth so a restart is not necessary.
   '
   With DevM
       
       If BitPerPixel > 0 Then
         .dmFields = DM_PELSWIDTH Or DM_PELSHEIGHT Or DM_BITSPERPEL
         .dmPelsWidth = XRes
         .dmPelsHeight = YRes
         .dmBitsPerPel = BitPerPixel
      Else
         .dmFields = DM_PELSWIDTH Or DM_PELSHEIGHT
         .dmPelsWidth = XRes
         .dmPelsHeight = YRes
       End If
   End With
   '
   ' Change the display settings to the specified graphics mode.
   '
   SCR_SetResolution = ChangeDisplaySettings(DevM, CDS_TEST)
   If SCR_SetResolution = dspSuccessfull Then
      Call ChangeDisplaySettings(DevM, CDS_UPDATEREGISTRY)
      Call SendMessage(HWND_BROADCAST, WM_DISPLAYCHANGE, SPI_SETNONCLIENTMETRICS, ByVal 0&)
   End If
End Function




Public Sub SCR_GetResolution(ByVal phDc As Long, ByRef XRes As Long, ByRef YRes As Long, ByRef Bpp As Integer)
   
   XRes = GetDeviceCaps(phDc, HORZRES)
   YRes = GetDeviceCaps(phDc, VERTRES)
   Bpp = GetDeviceCaps(phDc, BITSPIXEL)
   
End Sub


Public Sub CBO_SetDropDownWidth(ByVal cbohWnd As Long, ByVal NewWidth As Long)
   Call SendMessage(cbohWnd, CB_SETDROPPEDWIDTH, NewWidth, 0)
End Sub



Public Function SYS_GetWindowsVersion() As API_WindowVersion
Dim OSInfo As OSVERSIONINFO
   '
   ' See if we are running Windows 9x or NT.
   '
   OSInfo.dwOSVersionInfoSize = Len(OSInfo)
   Call GetVersionEx(OSInfo)
   SYS_GetWindowsVersion = OSInfo.dwPlatformId

End Function

Public Function SYS_CurrentMachineName() As String
Dim lSize As Long
Dim sBuffer As String
   
   sBuffer = Space(MAX_COMPUTERNAME_LENGTH + 1)
   lSize = Len(sBuffer)
   
   If GetComputerName(sBuffer, lSize) Then
      SYS_CurrentMachineName = Left$(sBuffer, lSize)
   End If
   
End Function

Public Function SYS_OpenFolder(ByVal pHwnd As Long, ByVal Message As String) As String
Const MAX_PATH = 256
Dim bi As BROWSEINFO
Dim pidl As Long
Dim path As String
Dim pos As Integer
   
   SYS_OpenFolder = "" 'Fill the BROWSEINFO structure with the needed data
   'the calling app
   bi.hOwner = pHwnd
   'Pointer to the item identifier list specifying
   'the location of the "root" folder to browse from.
   'If NULL, the desktop folder is used.
   bi.pidlRoot = 0&
   'message to be displayed in the Browse dialog
   bi.lpszTitle = Message
   'the type of folder to return.
   bi.ulFlags = BIF_RETURNONLYFSDIRS
   'show the browse for folders dialog
   pidl = SHBrowseForFolder(bi)
   'the dialog has closed, so parse & display the
   'user's returned folder selection contained in pidl
   path = Space$(MAX_PATH)
   If SHGetPathFromIDList(ByVal pidl, ByVal path) Then
     pos = InStr(path, Chr$(0))
     SYS_OpenFolder = Left(path, pos - 1)
   End If
   Call CoTaskMemFree(pidl)
End Function


'####################END ENUM##################################'
' Convert an icon handle into an IPictureDisp.
Public Function IconToPicture(hIcon As Long) As IPictureDisp
Dim cls_id As CLSID
Dim hRes As Long
Dim new_icon As TypeIcon
Dim lpUnk As IUnknown

    With new_icon
        .cbSize = Len(new_icon)
        .picType = vbPicTypeIcon
        .hIcon = hIcon
    End With
    With cls_id
        .id(8) = &HC0
        .id(15) = &H46
    End With
    hRes = OleCreatePictureIndirect(new_icon, cls_id, 1, lpUnk)
    If hRes = 0 Then Set IconToPicture = lpUnk
End Function



Public Sub LST_SetTAB(ByVal pHwnd As Long, ParamArray pItem() As Variant)
'Set Text control to multi line
Dim A() As Long
Dim l As Long
Dim i As Integer

   l = SendMessage(pHwnd, LB_SETTABSTOPS, 0&, ByVal 0&) 'set list tabstops
   ReDim A(0 To (UBound(pItem) - LBound(pItem) + 1))
   For i = 0 To UBound(pItem) - LBound(pItem)
      A(i) = pItem(LBound(pItem) + i)
   Next i
   l = SendMessage(pHwnd, LB_SETTABSTOPS, (UBound(pItem) - LBound(pItem) + 1), A(0))
End Sub

Public Sub LSTV_ToggleHeader(ByVal pHandle As Long)
Dim hHeader As Long
Dim lStyle As Long
   hHeader = SendMessage(pHandle, LVM_GETHEADER, 0, ByVal 0&)
   lStyle = GetWindowLong(hHeader, GWL_STYLE)
   Call SetWindowLong(hHeader, GWL_STYLE, lStyle Xor HDS_BUTTONS)
End Sub

Public Sub SYS_Shutdow(ByVal pMode As API_ShutdownMode)
Dim lResult As Long
Dim tLuid As LUID
Dim tTokenPriv     As TOKEN_PRIVILEGES
Dim tPrevTokenPriv As TOKEN_PRIVILEGES
Dim lToken         As Long
Dim lLenBuffer     As Long
Dim lMode As Long
   
   'Window9X
   If SYS_GetWindowsVersion <> wvWinN32NT Then
      Call ExitWindowsEx(pMode, 0)
      Exit Sub
   End If
   
   'Windows NT
   lResult = OpenProcessToken(GetCurrentProcess(), TOKEN_ADJUST_PRIVILEGES Or TOKEN_QUERY, lToken)
   If lResult = 0 Then
      Exit Sub 'Failed
   End If
   lResult = LookupPrivilegeValue(0&, "SeShutdownPrivilege", tLuid)
   If lResult = 0 Then Exit Sub 'Failed
   '
   ' Populate the new TOKEN_PRIVILEGES values with the LUID
   ' and allow your current process to shutdown the computer.
   '
   With tTokenPriv
       .PrivilegeCount = 1
       .Privileges.Attributes = SE_PRIVILEGE_ENABLED
       .Privileges.pLuid = tLuid
      lResult = AdjustTokenPrivileges(lToken, False, tTokenPriv, Len(tPrevTokenPriv), tPrevTokenPriv, lLenBuffer)
   End With
   
   If lResult = 0 Then
       Exit Sub 'Failed
   Else
       If Err.LastDllError = ERROR_NOT_ALL_ASSIGNED Then Exit Sub 'Failed
   End If
   '
   '  Shutdown Windows.
   '
   Call ExitWindowsEx(lMode, 0)
   
End Sub

Public Sub SYS_ShellAndWait(ByVal program_name As String)
On Error GoTo 0
Dim process_id As Long
Dim process_handle As Long

    ' Start the program.
    process_id = Shell(program_name, vbNormalFocus)
    ' Wait for the program to finish.
    ' Get the process handle.
    process_handle = OpenProcess(SYNCHRONIZE, 0, process_id)
    If process_handle <> 0 Then
        WaitForSingleObject process_handle, INFINITE
        CloseHandle process_handle
    End If
End Sub


Public Function SYS_GetFileIcon(ByVal FileName As String, Optional ByVal pLarge As Boolean = False) As IPictureDisp
Dim index As Integer
Dim hIcon As Long
Dim item_num As Long
Dim icon_pic As IPictureDisp
Dim sh_info As SHFILEINFO
Dim icon_size  As Long
   If pLarge Then
      icon_size = SHGFI_LARGEICON
   Else
      icon_size = SHGFI_SMALLICON
   End If
   SHGetFileInfo FileName, 0, sh_info, _
       Len(sh_info), SHGFI_ICON + icon_size
   hIcon = sh_info.hIcon
   Set icon_pic = IconToPicture(hIcon)
   Set SYS_GetFileIcon = icon_pic
End Function


Public Sub SYS_RemoveMenus(ByVal pHwnd As Long, _
                           ByVal remove_restore As Boolean, _
                           ByVal remove_move As Boolean, _
                           ByVal remove_size As Boolean, _
                           ByVal remove_minimize As Boolean, _
                           ByVal remove_maximize As Boolean, _
                           ByVal remove_seperator As Boolean, _
                           ByVal remove_close As Boolean)
Dim hMenu As Long
    
    ' Get the form's system menu handle.
    hMenu = GetSystemMenu(pHwnd, False)
    
    If remove_close Then DeleteMenu hMenu, 6, MF_BYPOSITION
    If remove_seperator Then DeleteMenu hMenu, 5, MF_BYPOSITION
    If remove_maximize Then DeleteMenu hMenu, 4, MF_BYPOSITION
    If remove_minimize Then DeleteMenu hMenu, 3, MF_BYPOSITION
    If remove_size Then DeleteMenu hMenu, 2, MF_BYPOSITION
    If remove_move Then DeleteMenu hMenu, 1, MF_BYPOSITION
    If remove_restore Then DeleteMenu hMenu, 0, MF_BYPOSITION
End Sub


Public Sub TXT_NumberOnly(ByVal pHwnd As Long)
Dim curstyle As Long

   curstyle = GetWindowLong(pHwnd, GWL_STYLE)
   curstyle = curstyle Or ES_NUMBER
   curstyle = SetWindowLong(pHwnd, GWL_STYLE, curstyle)
End Sub


Public Sub TXT_SetMargin(ByVal pHwnd As Long, ByVal pLeft As Long, ByVal pRight As Long)
Dim long_value As Long

    long_value = (pLeft * &H10000) + pRight

    SendMessage pHwnd, _
        EM_SETMARGINS, _
        EC_LEFTMARGIN Or EC_RIGHTMARGIN, _
        long_value
End Sub



Public Sub TXT_SetTAB(ByVal pHwnd As Long, ParamArray pItem() As Variant)
'Set Text control to multi line
Dim A() As Long
Dim l As Long
Dim i As Integer

   l = SendMessage(pHwnd, EM_SETTABSTOPS, 0, ByVal &O0)
   ReDim A(0 To (UBound(pItem) - LBound(pItem) + 1))
   For i = 0 To UBound(pItem) - LBound(pItem)
      A(i) = pItem(LBound(pItem) + i)
   Next i
   l = SendMessage(pHwnd, EM_SETTABSTOPS, (UBound(pItem) - LBound(pItem) + 1), A(0))
End Sub


Public Sub TXT_UpperCase(ByVal pHwnd As Long)
Dim Style As Long

    Style = GetWindowLong(pHwnd, GWL_STYLE)
    Style = Style Or ES_UPPERCASE
    Call SetWindowLong(pHwnd, GWL_STYLE, Style)
End Sub

Sub WINDOW_ClipConner(ByVal hWnd As Long, ByVal ClipWidth As Long, ByVal pConnerWidth As Long, ByVal pConnerHeight As Long)

   On Error Resume Next
   Dim hRgn As Long
   Dim rc As RECT

   Call GetClientRect(hWnd, rc)
   hRgn = CreateRoundRectRgn(rc.Left + ClipWidth, rc.Top + ClipWidth, rc.Right - ClipWidth + 1, rc.Bottom - ClipWidth + 1, pConnerWidth, pConnerHeight)
   Call SetWindowRgn(hWnd, hRgn, 1)
End Sub
