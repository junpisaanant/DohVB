Attribute VB_Name = "modRegistry"
Option Explicit

Private Const MODULE_NAME = "MRegitry"

Public Enum RegistryKeyConstants
   HKEY_CLASSES_ROOT = &H80000000
   HKEY_CURRENT_USER = &H80000001
   HKEY_LOCAL_MACHINE = &H80000002
   HKEY_USERS = &H80000003
   HKEY_PERFORMANCE_DATA = &H80000004
   HKEY_CURRENT_CONFIG = &H80000005
   HKEY_DYN_DATA = &H80000006
End Enum

Public gHost As String
Public gPort As String
Public gREG_PATH As String

Private Const REG_SZ = 1         ' Unicode null terminated string
Private Const ERROR_SUCCESS = 0&
Private Const ERROR_MORE_DATA = 234&

' Reg Create Type Values...
Private Const REG_OPTION_RESERVED = 0           ' Parameter is reserved
Private Const REG_OPTION_NON_VOLATILE = 0       ' Key is preserved when system is rebooted

' Reg Key Security Options
Private Const READ_CONTROL = &H20000
Private Const SYNCHRONIZE = &H100000
Private Const STANDARD_RIGHTS_ALL = &H1F0000
Private Const STANDARD_RIGHTS_READ = (READ_CONTROL)
Private Const STANDARD_RIGHTS_WRITE = (READ_CONTROL)
Private Const KEY_QUERY_VALUE = &H1
Private Const KEY_SET_VALUE = &H2
Private Const KEY_CREATE_SUB_KEY = &H4
Private Const KEY_ENUMERATE_SUB_KEYS = &H8
Private Const KEY_NOTIFY = &H10
Private Const KEY_CREATE_LINK = &H20
Private Const KEY_READ = ((STANDARD_RIGHTS_READ Or KEY_QUERY_VALUE Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY) And (Not SYNCHRONIZE))
Private Const KEY_WRITE = ((STANDARD_RIGHTS_WRITE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY) And (Not SYNCHRONIZE))
Private Const KEY_ALL_ACCESS = ((STANDARD_RIGHTS_ALL Or KEY_QUERY_VALUE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY Or KEY_CREATE_LINK) And (Not SYNCHRONIZE))

' Win32 Registry functions
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal Hkey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkm_RetCode As Long) As Long
Private Declare Function RegCreateKeyEx Lib "advapi32.dll" Alias "RegCreateKeyExA" (ByVal Hkey As Long, ByVal lpSubKey As String, ByVal Reserved As Long, ByVal lpClass As String, ByVal dwOptions As Long, ByVal samDesired As Long, lpSecurityAttributes As Any, phkm_RetCode As Long, lpdwDisposition As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal Hkey As Long) As Long

' Note that if you declare the lpData parameter as String, you must pass it By Value.
Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal Hkey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, lpData As Any, lpcbData As Long) As Long
Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal Hkey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, lpData As Any, ByVal cbData As Long) As Long
Private Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal Hkey As Long, ByVal lpSubKey As String) As Long

Public Const RET_NO_MORE_KEYS = 259&
Public Declare Function RegOpenKey Lib "advapi32.dll" Alias "RegOpenKeyA" (ByVal Hkey As Long, ByVal lpSubKey As String, phkResult As Long) As Long
'Public Declare Function RegEnumKeyEx Lib "advapi32.dll" Alias "RegEnumKeyExA" (ByVal Hkey As Long, ByVal dwIndex As Long, ByVal lpName As String, lpcbName As Long, ByVal lpReserved As Long, ByVal lpClass As String, lpcbClass As Long, lpftLastWriteTime As Any) As Long
Private Declare Function RegEnumKey Lib "advapi32.dll" Alias "RegEnumKeyA" (ByVal Hkey As Long, ByVal dwIndex As Long, ByVal lpName As String, ByVal cbName As Long) As Long
Private Declare Function RegQueryValue Lib "advapi32.dll" Alias "RegQueryValueA" (ByVal Hkey As Long, ByVal lpSubKey As String, ByVal lpValue As String, lpcbValue As Long) As Long
    
Public Function GetSetting(hKeyParent As RegistryKeyConstants, lpSubKey As String, lpValueName As String, Optional ByVal lpDefault As String) As String
On Error GoTo ErrHandler
   Dim Hkey As Long
   Dim lpType As Long
   Dim lpcbData As Long
   Dim sData As String
   Dim m_RetCode As Long
   
   GetSetting = lpDefault
   m_RetCode = RegOpenKeyEx(hKeyParent, lpSubKey, REG_OPTION_RESERVED, KEY_READ, Hkey)
   If (m_RetCode = ERROR_SUCCESS) Then
      m_RetCode = RegQueryValueEx(Hkey, lpValueName, REG_OPTION_RESERVED, lpType, 0&, lpcbData)
      sData = String$(lpcbData, vbNullChar)
      m_RetCode = RegQueryValueEx(Hkey, lpValueName, REG_OPTION_RESERVED, lpType, ByVal sData, lpcbData)
      If (m_RetCode = ERROR_SUCCESS) Then
         If lpcbData > 0 Then
            GetSetting = Left$(sData, lpcbData - 1)
         End If
      End If
   End If
   
   Exit Function
   
ErrHandler:
   If Hkey Then
      RegCloseKey Hkey
   End If
End Function

Public Function SaveSetting(hKeyParent As RegistryKeyConstants, lpSubKey As String, lpValueName As String, ByVal lpData As String) As Boolean
   On Error GoTo ErrHandler
   Dim Hkey As Long
   Dim lpdwDisposition As Long
   Dim m_RetCode As Long
   
   m_RetCode = RegCreateKeyEx(hKeyParent, lpSubKey, _
               REG_OPTION_RESERVED, vbNullString, _
               REG_OPTION_NON_VOLATILE, KEY_WRITE, _
               ByVal 0&, Hkey, lpdwDisposition)
   If (m_RetCode = ERROR_SUCCESS) Then
      lpData = lpData & vbNullChar
      m_RetCode = RegSetValueEx(Hkey, lpValueName, REG_OPTION_RESERVED, REG_SZ, ByVal lpData, Len(lpData))
      SaveSetting = (m_RetCode = ERROR_SUCCESS)
   End If
   
   Exit Function
   
ErrHandler:
   If Hkey Then
      RegCloseKey Hkey
   End If
End Function

' Delete all the key's subkeys.
Private Sub DeleteSubkeys(ByVal hKeyParent As RegistryKeyConstants, ByVal key_name As String)
Dim Hkey As Long
Dim subkeys As Collection
Dim subkey_num As Long
Dim length As Long
Dim subkey_name As String

   If Right$(key_name, 1) = "\" Then
      key_name = Left$(key_name, Len(key_name) - 1)
   End If
   
   ' Open the key.
   If RegOpenKeyEx(hKeyParent, key_name, _
       0&, KEY_ALL_ACCESS, Hkey) <> ERROR_SUCCESS _
   Then
       MsgBox "Error opening key '" & key_name & "'"
       Exit Sub
   End If

   ' Enumerate the subkeys.
   Set subkeys = New Collection
   subkey_num = 0
   Do
      ' Enumerate subkeys until we get an error.
      length = 256
      subkey_name = Space$(length)
      If RegEnumKey(Hkey, subkey_num, subkey_name, length) <> ERROR_SUCCESS Then Exit Do
      subkey_num = subkey_num + 1
      subkey_name = Left$(subkey_name, InStr(subkey_name, Chr$(0)) - 1)
      subkeys.Add subkey_name
   Loop
    
   ' Recursively delete the subkeys and their subkeys.
   For subkey_num = 1 To subkeys.count
      ' Delete the subkey's subkeys.
       DeleteSubkeys hKeyParent, key_name & "\" & subkeys(subkey_num)
      ' Delete the subkey.
       RegDeleteKey Hkey, subkeys(subkey_num)
   Next subkey_num

   ' Close the key.
   RegCloseKey Hkey
End Sub

Public Function getRegistry() As Boolean
   Dim pMustGet As Boolean
   pMustGet = False
   getRegistry = False
   gHost = GetSetting(HKEY_LOCAL_MACHINE, gREG_PATH, "Server")
   If gHost = "" Then
      pMustGet = True
   End If
   gPort = GetSetting(HKEY_LOCAL_MACHINE, gREG_PATH, "Port")
   If gPort = "" Then
      pMustGet = True
   End If
   If Not pMustGet Then
      getRegistry = True
   End If
End Function

Public Sub DeleteKeyAppNode(hKeyParent As RegistryKeyConstants, ByVal key_name As String, APP_CODE As String)
Dim Hkey As Long
Dim subkeys As Collection
Dim subkey_num As Long
Dim length As Long
Dim subkey_name As String

   If Right$(key_name, 1) = "\" Then
      key_name = Left$(key_name, Len(key_name) - 1)
   End If

    ' Open the key.
   If RegOpenKeyEx(hKeyParent, key_name, 0&, KEY_ALL_ACCESS, Hkey) <> ERROR_SUCCESS Then
       'MsgBox "Error opening key '" & key_name & "'"
       Exit Sub
   End If

   ' Enumerate the subkeys.
   Set subkeys = New Collection
   subkey_num = 0
   Do
      ' Enumerate subkeys until we get an error.
      length = 256
      subkey_name = Space$(length)
      If RegEnumKey(Hkey, subkey_num, subkey_name, length) <> ERROR_SUCCESS Then Exit Do
      subkey_num = subkey_num + 1
      subkey_name = Left$(subkey_name, InStr(subkey_name, Chr$(0)) - 1)
           
      If CheckDeleteAppNode(subkey_name) Then
         subkeys.Add subkey_name
      End If
   Loop
   
   ' Recursively delete the subkeys and their subkeys.
   For subkey_num = 1 To subkeys.count
      ' Delete the subkey's subkeys.
      Call DeleteSubkeys(hKeyParent, key_name & "\" & subkeys(subkey_num))

      ' Delete the subkey.
      Call RegDeleteKey(Hkey, subkeys(subkey_num))
   Next subkey_num

   ' Close the key.
   Call RegCloseKey(Hkey)
   
End Sub

Private Function CheckDeleteAppNode(ByVal key_appcode As String) As Boolean
Dim strData As String
Dim result As Boolean
Dim d1 As Date
Dim d2 As Date
Dim day_num As Integer

   If key_appcode = APP_CODE Then
      result = False
      GoTo BEFORE_EXIT
   End If
   
   strData = Trim$(GetSetting(HKEY_LOCAL_MACHINE, REGISTRY_PATH & "\" & key_appcode, REG_LAST_LOGIN))
   strData = Left$(strData, 10)
   
   If strData <> "" Then
   
      d1 = Str2Date(strData)
      d2 = Str2Date(gCurrentDate)
      day_num = DateDiff("d", d1, d2)
   
      If day_num > 30 Then
         'เกิน 30 วัน
         result = True
         GoTo BEFORE_EXIT
      Else
         result = False
         GoTo BEFORE_EXIT
      End If
   Else
      result = True
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   CheckDeleteAppNode = result
End Function
