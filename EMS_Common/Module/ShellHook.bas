Attribute VB_Name = "modShellHook"
Option Explicit

Private Const MODULE_NAME = "modShellHook"

Private Enum eWH
   WH_SHELL = 10
End Enum

Private Enum eHSHELL
   HSHELL_WINDOWCREATED = 1
   HSHELL_WINDOWDESTROYED = 2
   HSHELL_ACTIVATESHELLWINDOW = 3
   HSHELL_WINDOWACTIVATED = 4
   HSHELL_GETMINRECT = 5
   HSHELL_REDRAW = 6
   HSHELL_TASKMAN = 7
   HSHELL_LANGUAGE = 8
End Enum

Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" ( _
   ByVal idHook As eWH, _
   ByVal lpfn As Long, _
   ByVal hmod As Long, _
   ByVal dwThreadId As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" ( _
   ByVal hHook As Long) As Long
Private Declare Function CallNextHookEx Lib "user32" ( _
   ByVal hHook As Long, _
   ByVal nCode As Long, _
   ByVal wParam As Long, _
   ByVal lParam As Long) As Long

'----
Private m_objShellHookEvent As CShellHookEvent
Private m_hShellHook As Long

Sub Initialize()
#If DEBUG_MODE Then
#Else
   On Error GoTo ErrHan
   Const FUNC_NAME = "Initialize"
   
   Set m_objShellHookEvent = New CShellHookEvent
   
   m_hShellHook = SetWindowsHookEx(WH_SHELL, AddressOf shell_hook_proc, App.hInstance, GetCurrentThreadId())
   If m_hShellHook = 0 Then
      Err.Raise vbObjectError, , "Line 1 SetWindowsHookEx WH_SHELL failed:" & Err.LastDllError
   End If
   
   Exit Sub
ErrHan:
   Call gErrhandler.LogError(MODULE_NAME, FUNC_NAME)
   Err.Raise gErrhandler.LastErrNo, FUNC_NAME, gErrhandler.LastErrMsg
#End If
End Sub

Public Sub TerminateHook()
#If DEBUG_MODE Then
#Else
   On Error GoTo ErrHan
   Const FUNC_NAME = "Terminate"
   
   If m_hShellHook Then
      Call UnhookWindowsHookEx(m_hShellHook)
      m_hShellHook = 0
   End If
   
   Exit Sub
ErrHan:
   Call gErrhandler.LogError(MODULE_NAME, FUNC_NAME)
   Err.Raise gErrhandler.LastErrNo, FUNC_NAME, gErrhandler.LastErrMsg
#End If
End Sub

Property Get ShellHookEvent() As CShellHookEvent
   On Error GoTo ErrHan
   Const FUNC_NAME = "PropGet_ShellHookEvent"
   Set ShellHookEvent = m_objShellHookEvent
   Exit Property
ErrHan:
   Call gErrhandler.LogError(MODULE_NAME, FUNC_NAME)
   Err.Raise gErrhandler.LastErrNo, FUNC_NAME, gErrhandler.LastErrMsg
End Property

Private Function lo_word(ByVal dword As Long) As Integer
   If dword And &H8000& Then
      lo_word = &H8000& Or (dword And &H7FFF&)
   Else
      lo_word = dword And &HFFFF&
   End If
End Function


Private Function shell_hook_proc(ByVal idHook As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
#If DEBUG_MODE Then
#Else
   If idHook = HSHELL_LANGUAGE Then
      Dim LocID As Long
      LocID = lo_word(lParam)
      shell_hook_proc = CallNextHookEx(m_hShellHook, idHook, wParam, ByVal lParam)
      Call m_objShellHookEvent.LangaugeChange(LocID)
      Exit Function
   End If
   shell_hook_proc = CallNextHookEx(m_hShellHook, idHook, wParam, ByVal lParam)
#End If
End Function


