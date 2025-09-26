Attribute VB_Name = "ExportFile"
Option Explicit

Private tsmFile As TextStream
Private mFormatFileType1 As String
Private mFormatFileType2 As String

Public Function ExportFile(FileName As String, pColumn() As String, pData As CgrdArray) As Boolean
On Error GoTo ErrHandle

   Call CreateFile(FileName)
   
   If tsmFile Is Nothing Then
      Call GetResMsg(0, "ไม่สามารถสร้างไฟล์ได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BeforeExit
   Else
   
   
      Call SetFileType(FileName)
   
      Call WriteFile(tsmFile, pColumn(), pData)
   End If
  ExportFile = True
BeforeExit:
   If Not tsmFile Is Nothing Then
      tsmFile.Close
      Set tsmFile = Nothing
   End If
   Exit Function
ErrHandle:
   MsgBox Err.Description & "(" & FileName & ")", vbCritical
   If Not tsmFile Is Nothing Then
      tsmFile.Close
      Set tsmFile = Nothing
   End If
End Function

Private Sub SetFileType(pFileName As String)

   Dim mFileType As String
   mFileType = Mid$(pFileName, InStrRev(pFileName, ".") + 1, Len(pFileName))
   
   If mFileType = "csv" Or mFileType = "CSV" Then
      mFormatFileType1 = ","
      mFormatFileType2 = """"
   ElseIf mFileType = "txt" Or mFileType = "TXT" Then
      mFormatFileType1 = "|"
      mFormatFileType2 = ""
   End If
   
End Sub

Private Sub CreateFile(Optional ByVal strFileName As String)
On Error GoTo ErrHandle

   Dim fGet As file
   Dim fsoFile As FileSystemObject

   Dim pPath() As String
   Dim i As Long
   Dim path As String
   pPath = Split(strFileName, "\")
   If UBound(pPath()) > 1 Then
      path = pPath(0)
      For i = 1 To UBound(pPath) - 1 'ไม่รวมพวก C:\ และไม่นับชื่อไฟล์
         path = path & "\" & pPath(i)
         If Len(Dir$(path, vbDirectory)) = 0 Then
            Call MkDir(path)
         End If
      Next i
   End If
   
   Set fsoFile = New FileSystemObject
   If fsoFile.FileExists(strFileName) Then              ' If this File exists
      Set fGet = fsoFile.GetFile(strFileName)        ' Get the file's information
      If fGet.Attributes And ReadOnly Then                 ' If this file is readonly
         If MsgBox(strFileName & " is Read Only. Would you like to continue?", vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BeforeExit
         End If
         fGet.Attributes = fGet.Attributes - ReadOnly
      End If
   Else
   End If
   Set tsmFile = fsoFile.CreateTextFile(strFileName, True, False)
   
BeforeExit:
   Set fGet = Nothing
   Set fsoFile = Nothing
   Exit Sub
ErrHandle:
   MsgBox Err.Description & "(" & strFileName & ")", vbCritical
   Set fsoFile = Nothing
   Set fGet = Nothing
End Sub

Private Function WriteFile(tsmFile As TextStream, pColumn() As String, pData As CgrdArray) As Boolean
On Error GoTo ErrHandle

      If Not tsmFile Is Nothing Then
   
         Dim i As Long
         Dim j As Long
         Dim k As Long
         Dim strprintH As String
         Dim strprintD As String
         
         For i = 0 To UBound(pColumn)
   
            If pColumn(i) <> "" Then
               strprintH = strprintH & mFormatFileType2 & pColumn(i) & mFormatFileType2 & mFormatFileType1
            End If
            
         Next i
         
         If Not strprintH = "" Then
            Call tsmFile.WriteLine(strprintH)
         End If
         
         For j = 1 To pData.ItemCount
         
            strprintD = ""
            For k = 0 To pData.ColumnCount - 1
               strprintD = strprintD & mFormatFileType2 & pData(j, k) & mFormatFileType2 & mFormatFileType1
            Next k
            
            Call tsmFile.WriteLine(strprintD)
            
         Next j
         
      End If

BeforeExit:
   Exit Function
ErrHandle:
   MsgBox Err.Description & "(" & "ไม่สามารถเขียนไฟล์ได้" & ")", vbCritical
End Function
