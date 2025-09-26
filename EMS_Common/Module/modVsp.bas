Attribute VB_Name = "modVSP"
Option Explicit
Private Const MODULE_NAME = "modMain"
Private Const CB_FINDSTRING = &H14C&
Private Const LB_FINDSTRING = &H18F&
Private Const CB_FINDSTRINGEXACT = &H158&
Private Const LB_FINDSTRINGEXACT = &H1A2&
Private Const CB_SHOWDROPDOWN = &H14F&
Private Const CB_SETDROPPEDWIDTH = &H160&
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

Public Function FindStringIndex(obj As Object, s As String, Optional pExact As Boolean = False) As Long
On Error GoTo ErrHandle
   If TypeOf obj Is ComboBox Then
      If pExact Then
         FindStringIndex = SendMessage(obj.hwnd, CB_FINDSTRINGEXACT, -1&, ByVal s)
      Else
         FindStringIndex = SendMessage(obj.hwnd, CB_FINDSTRING, -1&, ByVal s)
      End If
   ElseIf TypeOf obj Is ListBox Then
      If pExact Then
         FindStringIndex = SendMessage(obj.hwnd, LB_FINDSTRINGEXACT, -1&, ByVal s)
      Else
         FindStringIndex = SendMessage(obj.hwnd, LB_FINDSTRING, -1&, ByVal s)
      End If
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindStringIndex")
   Err.Raise gErrhandler.LastErrNo, "FindStringIndex", gErrhandler.LastErrMsg
End Function

Public Sub HilightText(obj As Object)
On Error GoTo ErrHandle
   With obj
      .SelStart = 0
      .SelLength = Len(.Text)
   End With
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightText")
   Resume Next
End Sub
Public Function VSP_CalTable(ByVal pRaw As String, pWidth As Long, pPer() As Long, Optional newlineSymbol As String = ";") As String
Dim strTemp As String
Dim i As Long
Dim count As Long
Dim iPer As Long
Dim tPer As Long
Dim total As Long
Dim Prefix() As String
Dim value() As Long
Dim iTemp As Long
   
   pRaw = Trim$(pRaw)
   If Len(pRaw) <= 0 Then
      VSP_CalTable = ""
      Exit Function
   End If
   count = 0
   iPer = 1
   total = 0
   strTemp = ""
   While iPer <= Len(pRaw)
      If val(Mid$(pRaw, iPer, 1)) <= 0 And (Mid$(pRaw, iPer, 1) <> "0") Then
         strTemp = strTemp & Mid$(pRaw, iPer, 1)
      Else
         count = count + 1
         ReDim Preserve Prefix(count)
         ReDim Preserve value(count)
         Prefix(count) = strTemp
         tPer = InStr(iPer, pRaw, "|")
         If tPer <= 0 Then tPer = InStr(iPer, pRaw, newlineSymbol)

         value(count) = val(Mid$(pRaw, iPer, tPer - iPer))
         total = total + value(count)
         iPer = tPer
         strTemp = ""
      End If
      iPer = iPer + 1
   Wend
   strTemp = ""
   ReDim pPer(count)
   For i = 1 To count - 1
      iTemp = CInt((value(i) * pWidth) / total)
      strTemp = strTemp & Trim$(Prefix(i)) & Trim$(str$(iTemp)) & "|"
      If i = 1 Then
         pPer(i - 1) = iTemp
      Else
         pPer(i - 1) = pPer(i - 2) + iTemp
      End If
   Next i
   strTemp = strTemp & Trim$(Prefix(i)) & Trim$(str$(((value(i) * pWidth) / total))) & newlineSymbol
   If i > 1 Then
      iTemp = CInt((value(i) * pWidth) / total)
      pPer(i - 1) = pPer(i - 2) + iTemp
   End If
   VSP_CalTable = strTemp
End Function

