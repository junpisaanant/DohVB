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


Public Property Get ConState() As eAppServerConnectionState
   ConState = m_eConState
End Property

Public Sub DisConnect()
On Error Resume Next
   If m_AS Is Nothing Then Exit Sub
   m_AS.DisConnect
   m_eConState = csDisconnect
End Sub

Public Function GetValue(ByVal Name As String, Optional ByVal Index = -1) As String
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


Public Function AddValue(ByVal Name As String, ByVal Value As String, Optional ByVal Index = -1) As Boolean
On Error GoTo ErrHandle
Dim b As Boolean

   AddValue = False
   
   If m_bClearInBuff Then
      If Not m_AS.SASDClear(m_inSASD) Then
         m_sErrMsg = "[AddValue]" & m_AS.GetLastError
         Exit Function
      End If
      m_bClearInBuff = False
   End If
   
   If Index < 0 Then
      b = m_AS.SASDAddVar(m_inSASD, Name, Value)
   Else
      b = m_AS.SASDAddVar(m_inSASD, Name & "[" & Index & "]", Value)
   End If
   
   If Not b Then
      m_sErrMsg = "[AddValue]" & m_AS.GetLastError
      Exit Function
   End If
   
   AddValue = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_bClearInBuff = True
   m_sErrMsg = "[AddValue]" & Error$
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
   End If
   
   If Len(LogDir) = 0 Then
      m_AS.LogDir = App.path
   Else
      m_AS.LogDir = LogDir
   End If
   
   'Add Server (format host:port,host:port)
   m_AS.RemoveAllServer
   arr1 = Split(ServerList, ",")
   For i = LBound(arr1) To UBound(arr1)
      arr2 = Split(arr1(i), ":")
      If Not m_AS.AddServer(arr2(0), val(arr2(1))) Then
         m_sErrMsg = "[Initialize]" & m_AS.GetLastError
         Exit Function
      End If
   Next i
   
   If Not m_AS.SetMKey(mKey) Then
      m_sErrMsg = "[Initialize]" & m_AS.GetLastError
      Exit Function
   End If
   
   If Not m_AS.SetQKey(qKey) Then
      m_sErrMsg = "[Initialize]" & m_AS.GetLastError
      Exit Function
   End If
   
   Initialize = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_sErrMsg = "[Initialize]" & Error$
End Function

Property Get ErrMsg() As String
   ErrMsg = "[CAppServer]" & m_sErrMsg
End Property

Public Function Connect() As Boolean
On Error GoTo ErrHandle

   Connect = False
   If m_AS Is Nothing Then
      m_sErrMsg = "[Connect]Does not initialize"
      Exit Function
   End If
   
   If m_eConState = csConnect Then
      m_sErrMsg = "[Connect]Already connect to server"
      Exit Function
   End If
   
   If Not Initialize(m_Form, m_sServer, m_smKey, m_sqKey, False) Then Exit Function
   
   If Not m_AS.Connect() Then
      m_sErrMsg = "[Connect]" & m_AS.GetLastError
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
   m_sErrMsg = "[Connect]" & Error$
End Function


Public Function CallService(ByVal ServiceName As String, Optional ByVal TimeOut As Long = 60) As Boolean
On Error GoTo ErrHandle
   CallService = False
   
   If m_AS Is Nothing Then
      m_sErrMsg = "[CallService]does not initialize"
      Exit Function
   End If
   
   If m_inSASD = 0 Then
      m_sErrMsg = "[CallService]Input buffer is null"
      Exit Function
   End If
   
   If m_outSASD <> 0 Then
      If Not m_AS.SASDFree(m_outSASD) Then
         m_sErrMsg = "[CallService]" & m_AS.GetLastError
         Exit Function
      End If
      m_outSASD = 0
   End If
   
   m_outSASD = m_AS.CallService(ServiceName, m_inSASD, TimeOut)
   m_bClearInBuff = True
   If m_outSASD <= 0 Then
      m_eConState = csDisconnect
      m_sErrMsg = "[CallService]" & m_AS.GetLastError
      Exit Function
   End If
      
   CallService = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   m_bClearInBuff = True
   m_sErrMsg = "[CallService]" & Error$
End Function


Private Sub Class_Initialize()
On Error GoTo Error_Handle
   m_sErrMsg = ""
   m_sServer = ""
   m_smKey = ""
   m_sqKey = ""
   m_eConState = csDisconnect
   m_bClearInBuff = 0
   m_inSASD = 0
   m_outSASD = 0
   Exit Sub
Error_Handle:
   m_sErrMsg = "[Class_Initialize]" & Error$
End Sub


Private Sub Class_Terminate()
On Error GoTo Error_Handle

   If Not (m_AS Is Nothing) Then
      If m_inSASD > 0 Then m_AS.SASDFree (m_inSASD)
      If m_outSASD > 0 Then m_AS.SASDFree (m_outSASD)
      Set m_AS = Nothing
   End If
   Set m_Form = Nothing
      
   Exit Sub
Error_Handle:
   m_sErrMsg = "[Class_Initialize]" & Error$
End Sub


