VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSMFStore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const cGRID_CHECKED = "-1"
Private Const cGRID_UNCHECKED = "0"
Private Const MODULE_NAME = "clsSMFStore"
Private mArray As CgrdArray
Private keyStore As Dictionary
Private chkColIndex As Long
Private keyColIndex As Long
Private Sub Class_Initialize()
    Set keyStore = New Dictionary
    Set mArray = New CgrdArray
    chkColIndex = 0
    keyColIndex = 1
End Sub

Public Property Let assignChkColIndex(ByVal idx As Long)
On Error GoTo ErrHandle

    chkColIndex = idx
    
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_assignChkColIndex")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let assignKeyColIndex(ByVal idx As Long)
On Error GoTo ErrHandle

    keyColIndex = idx
    
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_assignKeyColIndex")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Sub newRow(pData As Variant)
On Error GoTo ErrHandle

    mArray.Add (pData)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "newRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Get GRID_CHECKED() As String
    GRID_CHECKED = cGRID_CHECKED
End Property

Public Property Get GRID_UNCHECKED() As String
    GRID_UNCHECKED = cGRID_UNCHECKED
End Property

Public Function allChecked() As Boolean
On Error GoTo ErrHandle
    Dim i As Long
    Dim dtArrayKeys As Collection
    Dim aChecked As Boolean
    Dim k As Variant
    Set dtArrayKeys = New Collection
    'allChecked = (mArray.ItemCount = keyStore.count)
    For i = 1 To mArray.ItemCount
        If mArray(i, chkColIndex) = GRID_CHECKED Then
            dtArrayKeys.Add CStr(mArray(i, keyColIndex)), CStr(mArray(i, keyColIndex))
        End If
    Next
    aChecked = (dtArrayKeys.count = mArray.ItemCount)
    If aChecked Then
        For Each k In keyStore.keys
            'If Not isKeyExists(CStr(dtArrayKeys(i))) Then
            If Not isKeyExists(CStr(k)) Then
                aChecked = False
                Exit For
            End If
        Next
    End If
    allChecked = aChecked
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "allChecked")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Property Get isDataEmpty() As Boolean
On Error GoTo ErrHandle

    isDataEmpty = mArray.ItemCount = 0
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "isDataEmpty")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get selectedRowCount() As Long
On Error GoTo ErrHandle

    selectedRowCount = keyStore.count
    
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "selectedRowCount")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Function getSelectedRowKeys() As Dictionary
On Error GoTo ErrHandle

    Dim res As Dictionary
    Dim v As Variant

    Set res = New Dictionary
    For Each v In keyStore.keys
        res.Add CStr(v), CStr(keyStore.Item(v))
    Next
    Set getSelectedRowKeys = res
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getSelectedRowKeys")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Sub addSelectedRowKey(ByVal key As String)
On Error GoTo ErrHandle

    If Not isKeyExists(key) Then keyStore.Add key, key
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "addSelectedRowKey")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub removeSelectedRowKey(ByVal key As String)
On Error GoTo ErrHandle

    If isKeyExists(key) Then keyStore.Remove key
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "removeSelectedRowKey")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub setSelectedRowKeys(dict As Dictionary)
On Error GoTo ErrHandle

    If dict Is Nothing Then
        If keyStore Is Nothing Then Set keyStore = New Dictionary
    Else
        Dim v As Variant
        For Each v In dict.keys
            keyStore.Add CStr(v), CStr(dict.Item(v))
        Next
    End If
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setSelectedRowKeys")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function getSelectedItemDesc(ByVal colNum As Long) As String
On Error GoTo ErrHandle

    Dim name As String
    If keyStore.count = 1 Then
        Dim i As Long
        For i = 0 To mArray.ItemCount
            If mArray.data(i, chkColIndex) = GRID_CHECKED Then
                name = mArray.data(i, colNum)
                Exit For
            End If
        Next
    Else
        name = ""
    End If
    getSelectedItemDesc = name
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getSelectedItemDesc")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function isRowChecked(ByVal key As String) As Boolean
On Error GoTo ErrHandle

    Dim checked As Boolean
'    Dim storedKey As Variant
'    checked = False
'
'    For Each storedKey In keyStore
'        If CStr(storedKey) = key Then
'            checked = True
'            Exit For
'        End If
'    Next

    checked = isKeyExists(key)

    isRowChecked = checked
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "isRowChecked")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function isKeyExists(ByVal key As String) As Boolean
'On Error Resume Next
'    If col Is Nothing Then
'        keyStore.Item key
'    Else
'        col.Item key
'    End If
'    isKeyExists = (Err.Number = 0)
'    Err.Clear
    isKeyExists = keyStore.Exists(key)
End Function

Public Sub clearSelectedRowKeys()
On Error GoTo ErrHandle

'    While keyStore.count > 0
'        keyStore.Remove (1)
'    Wend
    keyStore.RemoveAll
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearSelectedRowKeys")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Get dtArray() As CgrdArray
    Set dtArray = mArray
End Property

Public Sub dtArray_Init(ByVal size As Long)
On Error GoTo ErrHandle

    mArray.init (size)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dtArray_Init")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub dtArray_Clear()
On Error GoTo ErrHandle

    mArray.Clear
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dtArray_Clear")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub processAllCheck(ByVal isChecked As Boolean)
On Error GoTo ErrHandle

    Dim i As Long
    
    Call clearSelectedRowKeys
    For i = 1 To dtArray.ItemCount
        If isChecked Then
            dtArray(i, chkColIndex) = GRID_CHECKED
            Call addSelectedRowKey(dtArray(i, keyColIndex))
        Else
            dtArray(i, chkColIndex) = GRID_UNCHECKED
        End If
    Next
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "processAllCheck")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub updateKeys()
On Error GoTo ErrHandle

    Dim i As Long
    Dim key As String
    Dim intersecKeys As Dictionary
    Dim k As Variant
    
    Set intersecKeys = New Dictionary
    
    For i = 1 To mArray.ItemCount
        key = CStr(mArray(i, keyColIndex))
        If isKeyExists(key) Then
            intersecKeys.Add key, key
        End If
    Next
    
    Call clearSelectedRowKeys
    For Each k In intersecKeys.keys
        keyStore.Add CStr(k), CStr(intersecKeys.Item(k))
    Next
        
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "updateKeys")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function selectedRowKeysArray() As String()
On Error GoTo ErrHandle
        Dim result() As String
        If keyStore.count > 0 Then
            ReDim result(0 To keyStore.count - 1)
            Dim i As Long
            Dim v As Variant
            i = 0
            For Each v In keyStore.Items
                result(i) = CStr(v)
                i = i + 1
            Next
            Call modSort.Sort(result, LBound(result), UBound(result))
        Else
            ReDim result(0) As String
        End If
        selectedRowKeysArray = result
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "selectedRowKeysArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

