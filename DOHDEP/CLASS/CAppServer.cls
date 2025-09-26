VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CAppServer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit
Private Const MODULE_NAME = "CAppServer"
Public Enum eAppServerConnectionState
   csDisconnect = 0
   csConnect
End Enum

Public Enum eReturnCode
   rcNone = -1
   rcOK = 0
   rcPROJECT_RET_ERR_FIRST = 1000
   rcRET_INVALID_NOT_NULL = 1001
   rcRET_INVALID_FORMAT = 1002
   rcRET_DUPLICATE_DATA = 1003
   rcRET_DATA_NOT_FOUND = 1004
   rcRET_INVALID_PRECONDITION = 1005
   rcRET_INVALID_DATABASE = 1006
   rcRET_OVER_MAX_LIMIT_ROW = 1007
   RET_CODE_PASSWORD_EXPIRE = 2008
   RET_CODE_WARNING_CHANGE_PASSWORD = 2009
End Enum

Private m_sErrMsg As String
Private m_AS As SASc_5
Private m_sServer As String
Private m_Form As Form
Private m_smKey As String
Private m_sqKey As String
Private m_eConState As eAppServerConnectionState
Private m_bClearInBuff As Boolean
Private m_inSASD As Long
Private m_outSASD As Long

'packed
Private m_bPkFld As Boolean
Private m_bPkFldName As String
Private m_PkHash As Dictionary
Private m_PkBUff() As String
Private m_PkIdx As Long

Public Sub ClearBuffer()
   If m_inSASD <> 0 Then
      If m_AS.SASDClear(m_inSASD) Then
         m_bClearInBuff = False
      End If
   End If
   If m_outSASD <> 0 Then
      m_AS.SASDFree m_outSASD
      m_outSASD = 0
   End If
End Sub

Private Function ERR_FormatMsg(ByVal Src As String, ParamArray param()) As String
On Error GoTo ErrHandle
   Dim i As Long
   Src = Replace(Src, "\n", vbCrLf)
   For i = 0 To UBound(param)
      Src = Replace(Src, "$" & i, param(i))
   Next i
   
   ERR_FormatMsg = Src
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ERR_FormatMsg")
   Err.Raise gErrhandler.LastErrNo, "ERR_FormatMsg", gErrhandler.LastErrMsg
End Function


Public Property Get ConState() As eAppServerConnectionState
   ConState = m_eConState
End Property

Public Sub DisConnect()
On Error Resume Next
   If m_AS Is Nothing Then Exit Sub
   If m_inSASD <> 0 Then
      m_AS.SASDFree m_inSASD
      m_inSASD = 0
   End If
   
   If m_outSASD <> 0 Then
      m_AS.SASDFree m_outSASD
      m_outSASD = 0
   End If
   m_AS.DisConnect
   m_eConState = csDisconnect
End Sub

Public Property Get fmtDBErrMsg() As String
   fmtDBErrMsg = Me.GetValue("RET_DB_MSG")
End Property

Public Property Get fmtErrMsg() As String
On Error GoTo 0
   Dim MSG As String
   Dim param As String
   Dim var As Variant
   Dim i As Long
   
   MSG = Me.GetValue("RET_MSG_TH")
   If Len(MSG) = 0 Then
      MSG = Me.GetValue("RET_MSG")
   End If
   param = Me.GetValue("RET_MSG_PARAM")
   var = Split(param, "|")
   
   For i = 0 To UBound(var)
      MSG = Replace(MSG, "$" & i, var(i))
   Next i
   
   fmtErrMsg = MSG
   
End Property

Public Function GenFileName(ByVal Name As String, ByVal Index As Long) As String
   GenFileName = Name & "[" & Index & "]"
End Function

Public Function GetValue(ByVal Name As String, Optional ByVal Index As Long = -1) As String
On Error GoTo ErrHandle
   
   If Index < 0 Then
      GetValue = m_AS.SASDGetValue(m_outSASD, Name)
   Else
      GetValue = m_AS.SASDGetValue(m_outSASD, Name & "[" & Index & "]")
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_sErrMsg = "[GetValue]" & Error$
End Function



Public Function GetPackedValue(ByVal Name As String, ByVal Index As Long) As String
On Error GoTo ErrHandle
   Dim i As Long, idx As Long
   Dim s As String
   
   If Not m_bPkFld Then Exit Function
   If m_PkIdx <> Index Then
      m_PkIdx = Index
      s = m_AS.SASDGetValue(m_outSASD, m_bPkFldName & "[" & Index & "]")
      Erase m_PkBUff
      m_PkBUff = Split(s, Chr(255))
   End If
   
   GetPackedValue = m_PkBUff(val(m_PkHash.Item(Name)))
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_sErrMsg = "[GetPackedValue]" & Error$
End Function



Public Function AddValue(ByVal Name As String, ByVal Value As String, Optional ByVal Index = -1) As Boolean
On Error GoTo ErrHandle
Dim B As Boolean

   AddValue = False
   
   If m_bClearInBuff Then
      If Not m_AS.SASDClear(m_inSASD) Then
         m_sErrMsg = m_AS.GetLastError
         Exit Function
      End If
      m_bClearInBuff = False
   End If
   
   If Index < 0 Then
      B = m_AS.SASDAddVar(m_inSASD, Name, Value)
   Else
      B = m_AS.SASDAddVar(m_inSASD, Name & "[" & Index & "]", Value)
   End If
   
   If Not B Then
      m_sErrMsg = m_AS.GetLastError
      Exit Function
   End If
   
   AddValue = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_bClearInBuff = True
   m_sErrMsg = Error$
End Function


Public Function Initialize(pForm As Form, ByVal ServerList As String _
                        , ByVal mKey As String, ByVal qKey As String _
                        , Optional ByVal SaveVar As Boolean = True _
                        , Optional ByVal LogDir As String = "") As Boolean
On Error GoTo ErrHandle
Dim arr1 As Variant, arr2 As Variant
Dim i As Integer

   Initialize = False
   'Keep setting
   If SaveVar Then
      Set m_Form = pForm
      m_sServer = ServerList
      m_smKey = mKey
      m_sqKey = qKey
   
      Set m_AS = pForm.SASc_51
      m_AS.ReadTimeout = 120
      m_AS.WriteTimeout = 120
   End If
   
   If Len(LogDir) = 0 Then
      m_AS.LogDir = App.path
   Else
      m_AS.LogDir = LogDir
   End If
   
   'Add Server (format host:port,host:port)
   m_AS.RemoveAllServer
   'ServerList = "192.2.200.37:10011"
   arr1 = Split(ServerList, ",")
   For i = LBound(arr1) To UBound(arr1)
      arr2 = Split(arr1(i), ":")
      If Not m_AS.AddServer(arr2(0), val(arr2(1))) Then
         m_sErrMsg = m_AS.GetLastError
         Exit Function
      End If
   Next i
   
   If Not m_AS.SetMKey(mKey) Then
      m_sErrMsg = m_AS.GetLastError
      Exit Function
   End If
   
   If Not m_AS.SetQKey(qKey) Then
      m_sErrMsg = m_AS.GetLastError
      Exit Function
   End If
   'Call m_AS.AddMapServer("172.16.1.5", 10031, "192.2.200.37", 10031)
   Initialize = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_sErrMsg = Error$
End Function


Property Get ErrMsg() As String
   ErrMsg = m_sErrMsg
End Property

Public Function Connect() As Boolean
On Error GoTo ErrHandle

   Connect = False
   If m_AS Is Nothing Then
      m_sErrMsg = "Does not initialize"
      Exit Function
   End If
   
   If m_eConState = csConnect Then
      m_sErrMsg = "Already connect to server"
      Exit Function
   End If
   
   If Not Initialize(m_Form, m_sServer, m_smKey, m_sqKey, False) Then Exit Function
   
   If Not m_AS.Connect() Then
      'm_sErrMsg = m_AS.GetLastError
      'If Len(m_sErrMsg) = 0  or Then
         m_sErrMsg = "ไม่สามารถติดต่อกับ Server ได้"
      'End If
      Exit Function
   End If
   
   If m_inSASD = 0 Then
      m_inSASD = m_AS.SASDAlloc()
   End If
   m_eConState = csConnect
   m_bClearInBuff = True
   
   Connect = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_sErrMsg = Error$
End Function


Public Function CallService(ByVal ServiceName As String, Optional ByVal TimeOut As Long = 60) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim s As String
Dim col() As String
Dim pVarName As String
Dim pVarValue As String

   CallService = False
   TimeOut = 600
   If m_AS Is Nothing Then
      m_sErrMsg = "Does not initialize"
      Exit Function
   End If
   
   If m_inSASD = 0 Then
      m_sErrMsg = "Input buffer is null"
      Exit Function
   End If
   
   If m_outSASD <> 0 Then
      If Not m_AS.SASDFree(m_outSASD) Then
         m_sErrMsg = m_AS.GetLastError
         Exit Function
      End If
      m_outSASD = 0
   End If
   
   'Dump Input
   Call gErrhandler.WriteLog("=====================================================================")
   Call gErrhandler.WriteLog("#Calling Service: " & ServiceName)
   i = 0: pVarName = m_AS.SASDGetFirstVar(m_inSASD)
   Do While Len(pVarName) > 0
      pVarValue = m_AS.SASDGetValue(m_inSASD, pVarName)
      Call gErrhandler.WriteLog("#Input[" & i & "]: " & pVarName & "=[" & pVarValue & "]")
      pVarName = m_AS.SASDGetNextVar(m_inSASD)
      i = i + 1
   Loop
   
   m_outSASD = m_AS.CallService(ServiceName, m_inSASD, TimeOut)
   m_bClearInBuff = True
   If m_outSASD <= 0 Then
      m_eConState = csDisconnect
      m_sErrMsg = m_AS.GetLastError
      If m_sErrMsg = "[SASC5] Not connected" Then
         m_sErrMsg = ERR_FormatMsg("ระบบขาดการติดต่อกับเครื่อง Server\nกรุณาทำการ Login เข้าระบบใหม่")
      End If
      Call gErrhandler.WriteLog("!!!!!!!!!!Call service fail!!!!!!!!!!!!")
      Exit Function
   End If
   
   'Dump Output
   Call gErrhandler.WriteLog("---------------------------------------------------------------------")
   i = 0: pVarName = m_AS.SASDGetFirstVar(m_outSASD)
   Do While Len(pVarName) > 0
      pVarValue = m_AS.SASDGetValue(m_outSASD, pVarName)
      Call gErrhandler.WriteLog("#Output[" & i & "]: " & pVarName & "=[" & pVarValue & "]")
      pVarName = m_AS.SASDGetNextVar(m_outSASD)
      i = i + 1
   Loop
   
   'Check Result format type
   s = GetValue("PACKED_COLUMN")
   If Len(s) = 0 Then
      m_bPkFld = False
   Else
      m_bPkFld = True
      m_bPkFldName = GetValue("PACKED_FIELD_NAME")
      col = Split(s, "|")
      m_PkHash.RemoveAll
      For i = 0 To UBound(col)
         m_PkHash.Add col(i), CStr(i)
      Next i
      ReDim m_PkBUff(0 To UBound(col))
      m_PkIdx = -1
   End If
      
   CallService = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_bClearInBuff = True
   m_sErrMsg = Error$
End Function


Public Property Get ReturnCode() As eReturnCode
On Error GoTo 0
   Dim s As String
   Dim code As Long
   
   s = Me.GetValue("RET_CODE")
   code = val(s)
   If Len(s) = 0 Then
      ReturnCode = rcNone
      Exit Property
   End If
   ReturnCode = val(s)
'   Select Case code
'      Case 0
'         ReturnCode = rcOK
'
'      Case 1001
'         ReturnCode = rcApp_upd_constraint
'      Case 1002
'         ReturnCode = rcApp_del_constraint
'
'      Case Else
'         s = Me.GetValue("RET_DB_MSG")
'         If InStr(s, "ORA-00001") > 0 Then 'Unique Constraint
'            ReturnCode = rcDB_unique_constraint
'         ElseIf InStr(s, "ORA-02292") > 0 Then 'Unique Constraint
'            ReturnCode = rcDB_integrity_constraint
'         Else
'            ReturnCode = rcUnClassifyError
'         End If
'   End Select
   
End Property

Private Sub Class_Initialize()
On Error GoTo Error_Handle
   m_sErrMsg = ""
   m_sServer = ""
   m_smKey = ""
   m_sqKey = ""
   m_eConState = csDisconnect
   m_bClearInBuff = False
   m_inSASD = 0
   m_outSASD = 0
   
   Set m_PkHash = CreateObject("Scripting.Dictionary")
   
   Exit Sub
Error_Handle:
   m_sErrMsg = Error$
End Sub


Private Sub Class_Terminate()
On Error GoTo Error_Handle
   m_PkHash.RemoveAll
   Set m_PkHash = Nothing
   
   If Not (m_AS Is Nothing) Then
      If m_inSASD > 0 Then m_AS.SASDFree (m_inSASD)
      If m_outSASD > 0 Then m_AS.SASDFree (m_outSASD)
      Set m_AS = Nothing
   End If
   Set m_Form = Nothing
      
   Exit Sub
Error_Handle:
   m_sErrMsg = Error$
   If Len(m_sErrMsg) = 0 Then
      m_sErrMsg = "ไม่สามารถติดต่อกับ Server ได้"
   End If
End Sub






