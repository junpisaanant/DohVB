VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLookup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit
'**********************************'
'* File Name   : CLookup
'* Description : Store record that can access by index and key
'* Dependency  :
Private m_AppSvr As CAppServer
Private m_Data As Dictionary
Private m_ColHash As Dictionary
Private m_SgColumn As Dictionary
Private m_DataEx As Variant
Private m_lDataCount As Long
Private m_sServiceName As String
Private m_sInput() As String
Private m_lInputCount As Long
Private m_sInputValue() As String
Private m_sOutput() As String
Private m_lOutputCount As Long

Private m_sKey() As String
Private m_lKeyCount As Long
Private m_sErrMsg As String
Private Const MODULE_NAME As String = "CLookup"

Public Sub ManualAdd(ByVal Key As String, ParamArray ColValue())
On Error GoTo ErrHandle

   Dim i As Long, j As Long
   If (UBound(ColValue) - LBound(ColValue) + 1) < m_lOutputCount Then Exit Sub
   j = 0
   For i = LBound(ColValue) To UBound(ColValue)
      m_Data.Add Key & "[" & j & "]", ColValue(i)
      j = j + 1
   Next i
   m_lDataCount = m_lDataCount + 1
   Exit Sub
ErrHandle:
   
End Sub

Public Sub RebuildIndex()
   m_DataEx = m_Data.Items
End Sub


Private Sub Class_Initialize()
On Error GoTo 0
   Set m_Data = CreateObject("Scripting.Dictionary")
   Set m_ColHash = CreateObject("Scripting.Dictionary")
   Set m_SgColumn = CreateObject("Scripting.Dictionary")
   m_lInputCount = 0
   m_lOutputCount = 0
   m_lKeyCount = 0
   m_lDataCount = 0
End Sub

Private Sub Class_Terminate()
On Error GoTo 0
   Set m_AppSvr = Nothing
   m_Data.RemoveAll
   Set m_Data = Nothing
   m_ColHash.RemoveAll
   Set m_ColHash = Nothing
   m_SgColumn.RemoveAll
   Set m_SgColumn = Nothing
   Set m_DataEx = Nothing
   Erase m_sInput
   Erase m_sInputValue
   Erase m_sOutput
   Erase m_sKey
End Sub

Property Set CAppSvrObj(AppSvr As CAppServer)
On Error GoTo 0
   Set m_AppSvr = AppSvr
End Property

Property Let ServiceName(ByVal Service As String)
On Error GoTo 0
   m_sServiceName = Service
End Property

Public Sub Input_Clear()
On Error GoTo 0
   m_lInputCount = 0
   Erase m_sInput
   Erase m_sInputValue
End Sub

Public Sub Input_Add(ByVal Name As String, ByVal Value As String)
On Error GoTo 0
   ReDim Preserve m_sInput(0 To m_lInputCount)
   ReDim Preserve m_sInputValue(0 To m_lInputCount)
   m_sInput(m_lInputCount) = Name
   m_sInputValue(m_lInputCount) = Value
   m_lInputCount = m_lInputCount + 1
End Sub

Public Sub Output_Clear()
On Error GoTo 0
   m_lOutputCount = 0
   Erase m_sOutput
   m_ColHash.RemoveAll
   m_Data.RemoveAll
End Sub

Public Sub SgOutput_Clear()
On Error GoTo 0
   m_SgColumn.RemoveAll
End Sub


Public Function Output_Add(ByVal Name As String) As Boolean
On Error Resume Next
   Err.Clear
   m_ColHash.Add Name, m_lOutputCount
   If Err Then
      m_sErrMsg = "[Output_Add]" & Error$
      Exit Function
   End If
   ReDim Preserve m_sOutput(0 To m_lOutputCount)
   m_sOutput(m_lOutputCount) = Name
   m_lOutputCount = m_lOutputCount + 1
End Function

Public Function SgOutput_Add(ByVal Name As String) As Boolean
On Error Resume Next
   Err.Clear
   m_SgColumn.Add Name, ""
   If Err Then
      m_sErrMsg = "[SgOutput_Add]" & Error$
      Exit Function
   End If
End Function


Public Sub Key_Clear()
On Error GoTo 0
   m_lKeyCount = 0
   Erase m_sKey
End Sub

Public Sub Key_Add(ByVal Name As String)
On Error GoTo 0
   ReDim Preserve m_sKey(0 To m_lKeyCount)
   m_sKey(m_lKeyCount) = Name
   m_lKeyCount = m_lKeyCount + 1
End Sub

Public Function QueryData() As Boolean
On Error GoTo ErrHandle
   Dim i As Long, j As Long, n As Long
   Dim Key As String
   Dim sg As Variant
   
   QueryData = False
   
   
   'Init
   m_Data.RemoveAll
   m_lDataCount = 0
   For i = 0 To m_lInputCount - 1
      If Not m_AppSvr.AddValue(m_sInput(i), m_sInputValue(i)) Then
         m_sErrMsg = "[QueryData#1]" & m_AppSvr.ErrMsg
         Exit Function
      End If
   Next i
   'Call Service
   If Not m_AppSvr.CallService(m_sServiceName) Then
      m_sErrMsg = "[QueryData#2]" & m_AppSvr.ErrMsg
      Exit Function
   End If
   'Output
   If m_AppSvr.GetValue("RET_CODE") <> "0" Then
      m_sErrMsg = "[QueryData#2]" & g_SASC.fmtErrMsg
      Exit Function
   End If
   
   n = val(m_AppSvr.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Key = ""
      For j = 0 To m_lKeyCount - 1
         Key = Key & m_AppSvr.GetValue(m_sKey(j), i)
      Next j
      
      For j = 0 To m_lOutputCount - 1
         m_Data.Add Key & "[" & j & "]", m_AppSvr.GetValue(m_sOutput(j), i)
      Next j
      m_lDataCount = m_lDataCount + 1
   Next i
   m_DataEx = m_Data.Items
   'Get Single Field
   If m_SgColumn.Count > 0 Then
      sg = m_SgColumn.Keys
      For i = LBound(sg) To UBound(sg)
         m_SgColumn.Item(sg(i)) = m_AppSvr.GetValue(sg(i))
      Next i
   End If
   QueryData = True
   Exit Function
ErrHandle:
   m_sErrMsg = "[QueryData#E]" & Error$
End Function


Public Function RefreshData() As Boolean
On Error GoTo ErrHandle
Dim i As Long, j As Long, n As Long
Dim Key As String
   RefreshData = False
   

   m_Data.RemoveAll
   m_lDataCount = 0
     
   n = val(m_AppSvr.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Key = ""
      For j = 0 To m_lKeyCount - 1
         Key = Key & m_AppSvr.GetValue(m_sKey(j), i)
      Next j
      
      For j = 0 To m_lOutputCount - 1
         m_Data.Add Key & "[" & j & "]", m_AppSvr.GetValue(m_sOutput(j), i)
      Next j
      m_lDataCount = m_lDataCount + 1
   Next i
   m_DataEx = m_Data.Items
   RefreshData = True
   Exit Function
ErrHandle:
   m_sErrMsg = "[RefreshData#E]" & Error$
End Function



Public Property Get ErrMsg() As String
On Error GoTo 0
   ErrMsg = "[CLookup]" & m_sErrMsg
End Property

Public Property Get Count() As String
On Error GoTo 0
   Count = m_lDataCount
End Property

Public Property Get ValueEx(ByVal Row As Long, ByVal col As Variant) As String
On Error GoTo 0
   If IsNumeric(col) Then
      ValueEx = m_DataEx((Row * m_lOutputCount) + col)
   Else
      ValueEx = m_DataEx((Row * m_lOutputCount) + val(m_ColHash(col)))
   End If
End Property

Public Property Get Value(ByVal Key As String, ByVal col As Variant) As String
Attribute Value.VB_UserMemId = 0
On Error GoTo 0
   If IsNumeric(col) Then
      Value = m_Data(Key & "[" & col & "]")
   Else
      Value = m_Data(Key & "[" & m_ColHash(col) & "]")
   End If
End Property

Public Property Get SgValue(ByVal FieldName As String) As String
On Error GoTo 0
   SgValue = m_SgColumn(FieldName)
End Property

