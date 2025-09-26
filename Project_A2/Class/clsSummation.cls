VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSummation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 0

Private mTSum() As Double
Private mGSum() As Double
Private mColCount As Integer

Private Const MODULE_NAME As String = "clsSummation"

Private SUPPORT_CODE() As String

Public Property Get GET_SUMMARY(col As Integer) As Double
   If col > mColCount Then Exit Property
   If col < 0 Then Exit Property
   GET_SUMMARY = mGSum(col)
End Property

Public Property Get GET_TOTAL_SUMMARY(col As Integer) As Double
   If col > mColCount Then Exit Property
   If col < 0 Then Exit Property
   GET_TOTAL_SUMMARY = mTSum(col)
End Property

Public Function Init(pColCount As Integer) As Boolean
On Error GoTo ErrHandle
Dim i As Integer

   'SUPPORT_CODE = Array("I", "M", "D", "R")
   
   ReDim mTSum(0 To pColCount - 1) As Double
   ReDim mGSum(0 To pColCount - 1) As Double
   
   mColCount = pColCount
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Initial")
   err.Raise gErrhandler.LastErrNo, "Initial", gErrhandler.LastErrMsg
End Function

Public Sub AddValue(pColIndex As Integer, pValue As Double)
On Error GoTo ErrHandle
Dim i As Integer, j As Integer

   If pColIndex < 0 Then GoTo BEFORE_EXIT
   If pColIndex > (mColCount - 1) Then GoTo BEFORE_EXIT
   
   mTSum(pColIndex) = mTSum(pColIndex) + pValue
   mGSum(pColIndex) = mGSum(pColIndex) + pValue
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddValues")
   err.Raise gErrhandler.LastErrNo, "AddValues", gErrhandler.LastErrMsg
End Sub

Private Sub AddValuesInternal(data As Variant)
On Error GoTo ErrHandle

Dim i As Integer
Dim t As String
   
   For i = 0 To UBound(data) - 1
      t = CDbl(Unformat_Money(UnFormat_Number(data(i))))
      If IsNumeric(t) Then
         mGSum(i) = mGSum(i) + CDbl(t)
         mTSum(i) = mTSum(i) + CDbl(t)
      End If
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddValues")
   err.Raise gErrhandler.LastErrNo, "AddValues", gErrhandler.LastErrMsg
End Sub

Public Sub AddValues(pdata() As String)
On Error GoTo ErrHandle

   Call AddValuesInternal(pdata)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddValues")
   err.Raise gErrhandler.LastErrNo, "AddValues", gErrhandler.LastErrMsg
End Sub

Public Sub AddValuesV(pdata() As Variant)
On Error GoTo ErrHandle

   Call AddValuesInternal(pdata)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddValues")
   err.Raise gErrhandler.LastErrNo, "AddValues", gErrhandler.LastErrMsg
End Sub

'#####
'# I = Integer
'# M = Money
'# D = Double, 2 precision
'# R = Raw
'#####
Public Function GetSummation(pFormat As String, Optional pIsGSum As Boolean, Optional pResetGroupSum As Boolean = False) As String()
On Error GoTo ErrHandle
Dim i As Long, iStart As Long
Dim colFmt As String, conv As String
Dim bEOF As Boolean
Dim retResult() As String
Dim dblSummmer() As Double

   If pIsGSum Then
      dblSummmer = mGSum
   Else
      dblSummmer = mTSum
   End If
   
   If Not Right$(pFormat, 1) = "|" Then
      pFormat = pFormat & "|"
   End If
   
   ReDim retResult(mColCount) As String
   iStart = 1
   i = 0
   While Not bEOF And i < mColCount
      colFmt = GetParam(pFormat, iStart, bEOF)
      Select Case colFmt
         Case "{I}"
            conv = CInt(dblSummmer(i))
         Case "{M}"
            conv = Format_Money(CStr(dblSummmer(i)))
         Case "{D}"
            conv = Format_Number(CStr(dblSummmer(i)))
         Case "{R}"
            conv = CStr(dblSummmer(i))
         Case Else
            conv = colFmt
      End Select
      retResult(i) = conv
      i = i + 1
   Wend
   
   If pResetGroupSum Then
      For i = 0 To mColCount - 1
         mGSum(i) = 0
      Next i
   End If
   
   GetSummation = retResult
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSummation")
   err.Raise gErrhandler.LastErrNo, "GetSummation", gErrhandler.LastErrMsg
End Function

Public Function GetGroupSummationAndReset(pFormat As String) As String()
On Error GoTo ErrHandle
   
   GetGroupSummationAndReset = GetSummation(pFormat, True, True)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetGroupSummationAndReset")
   err.Raise gErrhandler.LastErrNo, "GetGroupSummationAndReset", gErrhandler.LastErrMsg
End Function

Public Function GetSumTotal(pFormat As String) As String()
On Error GoTo ErrHandle
   
   GetSumTotal = GetSummation(pFormat, False, True)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSumTotal")
   err.Raise gErrhandler.LastErrNo, "GetSumTotal", gErrhandler.LastErrMsg
End Function



