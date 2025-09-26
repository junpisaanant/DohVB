VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsImportFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "Import File"
'' FILE ''
Private mFileData As TextStream
Private fileType As String
Private sFileName As String
Private Const CONST_TXT_FILE = "txt"
Private Const CONST_CSV_FILE = "csv"
Private Const CONST_DIVIDE_TXT_FILE = "|"
Private Const CONST_DIVIDE_CSV_FILE = ","
Private mData As Collection
Private mLineData() As String
Private mLineNumber As Long
Private mColCount As Long


Public Property Get DATA() As Collection
   Set DATA = mData
End Property

Private Function StartEndCell(FileData As TextStream, DATA As String, ByRef index As Long) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim count As Long

BEGIN:
   i = InStr(index, DATA, """")
   If i = 0 Then
      DATA = DATA & vbNewLine & FileData.ReadLine
      GoTo BEGIN
   End If
   For i = i To Len(DATA)
      If Mid$(DATA, i, 1) = """" Then
         count = count + 1
      Else
         Exit For
      End If
      
   Next i
   
   If count Mod 2 = 0 Then
      StartEndCell = False
   Else
      StartEndCell = True
   End If
   
   index = i - 1
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StartEndCell")
   Err.Raise gErrhandler.LastErrNo, "StartEndCell", gErrhandler.LastErrMsg
End Function

Private Function AnalizeCsvFile(FileData As TextStream) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim DATA As String
   Dim index As Long
   Dim index2 As Long
   Dim tmpIndex As Long
   Dim tmpstr As String
   Dim count As Long
   Dim isBeginData As Boolean
   Dim isStartCell As Boolean
   Dim isEndCell As Boolean
   Dim isCsvMode As Boolean
   Dim sData As String
 AnalizeCsvFile = False
 isBeginData = False
BEGIN:
   If FileData.AtEndOfStream Then
      AnalizeCsvFile = True
      GoTo BEFORE_EXIT
   End If
   DATA = FileData.ReadLine
   'If Trim$(DATA) = "" Then GoTo BEGIN
   
   ReDim mLineData(mColCount) As String
   count = 0
   index = 0
   i = 1
   isStartCell = False
   isEndCell = False
   isCsvMode = True
   
'   If Right$(DATA, 1) <> "," Then DATA = DATA & ","
   DATA = "," & DATA
   
   'For i = 1 To Len(data)- 2
   
   While (True)
   
      If Not isStartCell Then
         tmpIndex = InStr(i, DATA, ",")
         If tmpIndex <= 0 Then
            tmpIndex = Len(DATA)
         End If
         tmpstr = Mid$(DATA, tmpIndex, 2)
         i = tmpIndex
      End If
      'If tmpStr = ",""" And Not isStartCell Then
      If tmpstr = ",""" And Not isStartCell Then
         If Not StartEndCell(FileData, DATA, i) Then
            index2 = i
            isEndCell = True
         End If
         index = tmpIndex
         isStartCell = True
         isCsvMode = True
         GoTo NEXT_LOOP
      ElseIf Not isStartCell Then
         index = tmpIndex
         isCsvMode = False
         isStartCell = True
         GoTo NEXT_LOOP
      End If
      

      If isStartCell And isCsvMode And Not isEndCell Then
      
         If Not StartEndCell(FileData, DATA, i) Then GoTo NEXT_LOOP
         index2 = i
         isEndCell = True
      ElseIf isStartCell And Not isEndCell And Not isCsvMode Then
         index2 = InStr(i, DATA, ",") - 1
         If index2 <= 0 Then
            index2 = Len(DATA)
         End If
         isEndCell = True
      End If
      
      If isStartCell And isEndCell Then
         isStartCell = False
         isEndCell = False
         
         sData = Mid(DATA, index + 1, index2 - index)
            
         If isCsvMode Then
            If Right$(sData, 1) = """" Then sData = Mid(sData, 1, Len(sData) - 1)
            If Left$(sData, 1) = """" Then sData = Mid(sData, 2, Len(sData))
         End If
         sData = Replace(sData, """""", """")
         
         mLineData(count) = Trim$(sData)
         count = count + 1
         i = i - 1
      End If
      
      If mColCount = count - 1 Then
         
         If Not isBeginData Then
            isBeginData = True
            GoTo BEGIN
         End If
         
         mData.Add mLineData
         ReDim mLineData(mColCount) As String
         count = 0
         GoTo BEGIN
      End If
      
NEXT_LOOP:
      i = i + 1
   Wend

AnalizeCsvFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AnalizeCsvFile")
   Err.Raise gErrhandler.LastErrNo, "AnalizeCsvFile", gErrhandler.LastErrMsg
End Function

Private Function getFileType(FileName As String) As Boolean
On Error GoTo ErrHandle
   
   getFileType = False
   Dim str() As String
   Dim size As Integer
   
   str = Split(FileName, ".")
   
   size = UBound(str)
   If size < 1 Then GoTo BEFORE_EXIT
 
   fileType = str(size)
   
   getFileType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getFileType")
   Err.Raise gErrhandler.LastErrNo, "getFileType", gErrhandler.LastErrMsg
End Function



Public Function OpenFile(FileName As String, ByRef FileData As TextStream, Colcount As Long) As Boolean
On Error GoTo ErrHandle
   
   Dim file As FileSystemObject
   
   
   OpenFile = False
   mLineNumber = 0
   mColCount = Colcount
   Set file = New FileSystemObject
   
   If Trim$(FileName) = "" Then GoTo BEFORE_EXIT
   If Not getFileType(FileName) Then GoTo BEFORE_EXIT
   
   
   Set FileData = file.OpenTextFile(FileName, ForReading, , TristateUseDefault)
   
   
   If fileType = CONST_CSV_FILE Then
   
   End If
   
   Set mFileData = FileData
   sFileName = FileName
   Set mData = New Collection
   OpenFile = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OpenFile")
   Err.Raise gErrhandler.LastErrNo, "OpenFile", gErrhandler.LastErrMsg
End Function

Public Function readFile(FileData As TextStream) As Boolean
On Error GoTo ErrHandle
   readFile = False
   Dim msg As String
   Dim index As Long
   ReDim mLineData(mColCount) As String
   index = 0
   
      Select Case fileType
         Case CONST_TXT_FILE, "TXT":
            Do While FileData.AtEndOfStream <> True
               mLineData = Split(FileData.ReadLine, CONST_DIVIDE_TXT_FILE)
               mData.Add mLineData
            Loop
            
         Case CONST_CSV_FILE, "CSV":
            
            If Not AnalizeCsvFile(FileData) Then
                  msg = "แถวที่ " & mLineNumber + 1 & " มีจำนวนคอลลัมน์ไม่ถูกต้อง"
                  MsgBox GetMsg(No_Data_Match, msg), vbCritical, MSG_TITLE_CRITICAL
               GoTo BEFORE_EXIT
            End If
         Case Else: GoTo BEFORE_EXIT
      End Select
   
   
   
   
   mLineNumber = mLineNumber + 1
   
   readFile = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "readFile")
   Err.Raise gErrhandler.LastErrNo, "readFile", gErrhandler.LastErrMsg
End Function
