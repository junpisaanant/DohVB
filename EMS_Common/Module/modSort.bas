Attribute VB_Name = "modSort"
Option Explicit
Private Const MODULE_NAME = "modSort"

Public Sub Sort(ByRef arr() As String, ByVal left As Long, ByVal right As Long)
On Error GoTo errHandle
   Dim low As Long, high As Long
   Dim pivotIndex As Long

   If left = right Then
      Exit Sub
   End If

   low = left
   high = right
   If left > right Then
      low = right
      high = left
   End If

   pivotIndex = low + (high - low) / 2
   pivotIndex = Partitioning(arr, low, high)
   If pivotIndex > low Then
      Call Sort(arr, low, pivotIndex - 1)
   End If
   If pivotIndex < high Then
      Call Sort(arr, pivotIndex + 1, high)
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Sort")
   Err.Raise gErrhandler.LastErrNo, "Sort", gErrhandler.LastErrMsg
End Sub

Public Function Partitioning(ByRef arr() As String, ByVal left As Long, ByVal right As Long) As Long
On Error GoTo errHandle
   Dim current As Long, upBound As Long, lastOpened As Long, pivotIndex As Long
   Dim pivot As String
   If left = right Then
      Partitioning = left
      Exit Function
   End If

   current = left
   upBound = right
   If left > right Then
      current = right
      upBound = left
   End If

   pivotIndex = current
   pivot = arr(pivotIndex)
   current = current + 1
   lastOpened = current
   While current <= upBound
      If arr(current) < pivot Then
         Call swap(arr, current, lastOpened)
         lastOpened = lastOpened + 1
      End If
      current = current + 1
   Wend
   Call swap(arr, pivotIndex, lastOpened - 1)
   Partitioning = lastOpened - 1

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Partitioning")
   Err.Raise gErrhandler.LastErrNo, "Partitioning", gErrhandler.LastErrMsg
End Function

Public Sub swap(ByRef arr() As String, ByVal i As Long, ByVal j As Long)
On Error GoTo errHandle
   Dim tmp As String

   If i = j Then
       Exit Sub
   End If

   tmp = arr(i)
   arr(i) = arr(j)
   arr(j) = tmp

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "swap")
   Err.Raise gErrhandler.LastErrNo, "swap", gErrhandler.LastErrMsg
End Sub
