Attribute VB_Name = "modCSShare"
Option Explicit
'************************************************************'
'* File Name   : modCSShare.bas
'* Create Date : 23/03/2004
'* Code By     : Opas Akkrajun
'* Description : Share module for CSXXX.cls class object
'************************************************************'
Private Const MODULE_NAME$ = "modCSShare"
' Error Messages
Public Enum enumCSErrCode
   csERR_FIELD_NAME_OVERFLOW = vbObjectError + 1
   csERR_DATA_OVERFLOW
End Enum

Public Enum eColFormat
   cfnone = 0
   cfInteger         'Exp 123
   cfFloat           'Exp 0.123
   cfFormatInteger   'Exp 1,234
   cfFormatFloat     'Exp 1,234.56
   cfDate
   cfDateTime
   cfUpperCase
End Enum

Public Enum enumDateFormat
   dfVarDate = 1
   dfVarStrLong_ENG
   dfVarStrlong_THA
   dfVarStrShort_ENG
   dfVarStrShort_THA
   dfVarStrYYYYMMDD_ENG
   dfVarStrDDMMYYYY_ENG
   dfVarStrDDMMYYYY_THA
   dfVarStrDDMMYY_ENG
   dfVarStrDDMMYY_THA
   dfVarStrDMYYYY_ENG
   dfVarStrDMYYYY_THA
   dfVarStrDMYY_ENG
   dfVarStrDMYY_THA
End Enum


Private Function ErrFmtSrc(ByVal proc As String) As String
   ErrFmtSrc = "[" & App.EXEName & "][" & MODULE_NAME & "][" & proc & "]"
End Function

Public Function Create_Dictionary() As Dictionary
On Error GoTo ErrHandle

   Set Create_Dictionary = CreateObject("Scripting.Dictionary")
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Err.Raise Err.Number, ErrFmtSrc("Create_Dictionary"), Err.Description
End Function

Public Function Create_FileSystem() As FileSystemObject
On Error GoTo ErrHandle

   Set Create_FileSystem = CreateObject("Scripting.FileSystemObject")
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Err.Raise Err.Number, ErrFmtSrc("Create_FileSystem"), Err.Description
End Function

Private Function isValidateDate(ByVal y As Long, ByVal m As Long, ByVal d As Long) As Boolean
On Error GoTo ErrHandle
   Dim tmp As Date
   
   tmp = DateSerial(y, m, d)
   If year(tmp) <> y Or month(tmp) <> m Or day(tmp) <> d Then Exit Function
   isValidateDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Err.Raise Err.Number, ErrFmtSrc("isValidateDate"), Err.Description
End Function

Public Function sprintf(ByVal Src As String, ParamArray param()) As String
On Error GoTo ErrHandle
   Dim i As Long, pos As Long, oldpos As Long, n As Long
   Dim s As String
   
   Src = Replace(Src, "\n", vbCrLf)
   n = Len(Src)
   s = ""
   i = 0
   oldpos = 1
   Do While oldpos < n And i <= UBound(param)
      pos = InStr(oldpos, Src, "%s")
      If pos = 0 Then Exit Do
      s = s & Mid$(Src, oldpos, pos - oldpos) & param(i)
      oldpos = pos + 2
      i = i + 1
   Loop
   If n - oldpos > 0 Then
      s = s & Mid$(Src, oldpos, n - oldpos)
   End If
   
   sprintf = s
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Err.Raise Err.Number, ErrFmtSrc("sprintf"), Err.Description
End Function


Public Function DateFormat(ByVal inDate As Variant _
                         , ByVal inFmt As enumDateFormat _
                         , ByVal outFmt As enumDateFormat _
                         , Optional ByVal isIncludeTime As Boolean = False _
                         , Optional ByRef isValidDate As Boolean) As Variant
On Error GoTo ErrHandle
   Static lkMonth() As String
   Static f As Long
   Dim dat() As String
   Dim datTime As String
   Dim d As Date
   Dim m As Long, tmp As Long, i As Long, base As Long
   
   If f = 0 Then
      f = 1
      lkMonth = Split("January|February|March|April|May|June|July|August|September|October|November|December|มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม|Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec|ม.ค.|ก.พ.|มี.ค.|เม.ย.|พ.ค.|มิ.ย.|ก.ค.|ส.ค.|ก.ย.|ต.ค.|พ.ย.|ธ.ค.", "|")
   End If
   'Convert inDate into Date
   Select Case inFmt
      Case dfVarDate
         d = inDate
         datTime = " " & Format(Hour(d), "00") & ":" & Format(Minute(d), "00") & ":" & Format(Second(d), "00")
         
      Case dfVarStrLong_ENG, dfVarStrShort_ENG
         base = IIf(inFmt = dfVarStrLong_ENG, 0, 36)
         dat = Split(Left$(inDate, 8), " ")
         If UBound(dat) < 2 Then GoTo EXIT_STR
         If UBound(dat) >= 3 Then datTime = " " & Trim$(dat(3))
         m = 0
         For i = base To base + 11
            If UCase(dat(1)) = UCase(lkMonth(i)) Then
               m = i - base + 1
               Exit For
            End If
         Next i
         If m = 0 Then GoTo EXIT_STR
         tmp = val(dat(2))
         If tmp < 100 Then
            tmp = tmp + 2000
            If tmp > 2075 Then tmp = tmp - 100
         End If
         If Not isValidateDate(tmp, m, dat(0)) Then GoTo EXIT_STR
         d = DateSerial(tmp, val(dat(1)), val(dat(0)))
         
      Case dfVarStrlong_THA, dfVarStrShort_THA
         base = IIf(inFmt = dfVarStrlong_THA, 12, 48)
         dat = Split(Left$(inDate, 8), " ")
         If UBound(dat) < 2 Then GoTo EXIT_STR
         If UBound(dat) >= 3 Then datTime = " " & Trim$(dat(3))
         m = 0
         For i = base To base + 11
            If dat(1) = lkMonth(i) Then
               m = i - base + 1
               Exit For
            End If
         Next i
         If m = 0 Then GoTo EXIT_STR
         tmp = val(dat(2))
         If tmp < 100 Then
            tmp = tmp + 2543
            If tmp - 543 > 2075 Then tmp = tmp - 100
         End If
         If Not isValidateDate(tmp, m - 543, dat(0)) Then GoTo EXIT_STR
         d = DateSerial(tmp - 543, val(dat(1)), val(dat(0)))
          
      Case dfVarStrYYYYMMDD_ENG
         datTime = " " & Trim$(Mid$(inDate, 12, 8))
         dat = Split(Left$(inDate, 10), "-")
         If UBound(dat) <> 2 Then GoTo EXIT_STR
         If Not isValidateDate(val(dat(0)), val(dat(1)), val(dat(2))) Then GoTo EXIT_STR
         d = DateSerial(val(dat(0)), val(dat(1)), val(dat(2)))
         
      Case dfVarStrDDMMYYYY_ENG, dfVarStrDMYYYY_ENG
         If inFmt = dfVarStrDDMMYYYY_ENG Then
            datTime = " " & Trim$(Mid$(inDate, 10, 8))
            dat = Split(Left$(inDate, 10), "/")
         Else
            dat = Split(Trim$(inDate), " ")
            If UBound(dat) >= 1 Then datTime = " " & Trim$(dat(1))
            dat = Split(dat(0), "/")
         End If
         
         If UBound(dat) <> 2 Then GoTo EXIT_STR
         If Not isValidateDate(val(dat(2)), val(dat(1)), val(dat(0))) Then GoTo EXIT_STR
         d = DateSerial(val(dat(2)), val(dat(1)), val(dat(0)))
         
      Case dfVarStrDDMMYYYY_THA, dfVarStrDMYYYY_THA
         If inFmt = dfVarStrDDMMYYYY_THA Then
            datTime = " " & Trim$(Mid$(inDate, 12, 8))
            dat = Split(Left$(inDate, 10), "/")
         Else
            dat = Split(Trim$(inDate), " ")
            If UBound(dat) >= 1 Then datTime = " " & Trim$(dat(1))
            dat = Split(dat(0), "/")
         End If
         If UBound(dat) <> 2 Then GoTo EXIT_STR
         If Not isValidateDate(val(dat(2)) - 543, val(dat(1)), val(dat(0))) Then GoTo EXIT_STR
         d = DateSerial(val(dat(2)) - 543, val(dat(1)), val(dat(0)))
         
      Case dfVarStrDDMMYY_ENG, dfVarStrDMYY_ENG
         If inFmt = dfVarStrDDMMYY_ENG Then
            datTime = " " & Trim$(Mid$(inDate, 10, 8))
            dat = Split(Left$(inDate, 8), "/")
         Else
            dat = Split(Trim$(inDate), " ")
            If UBound(dat) >= 1 Then datTime = " " & Trim$(dat(1))
            dat = Split(dat(0), "/")
         End If
         
         If UBound(dat) <> 2 Then GoTo EXIT_STR
         tmp = val(dat(2)) + 2000
         If tmp > 2075 Then tmp = tmp - 100
         If Not isValidateDate(tmp, val(dat(1)), val(dat(0))) Then GoTo EXIT_STR
         d = DateSerial(tmp, val(dat(1)), val(dat(0)))
         
      Case dfVarStrDDMMYY_THA, dfVarStrDMYY_THA
         If inFmt = dfVarStrDDMMYY_THA Then
            datTime = " " & Trim$(Mid$(inDate, 10, 8))
            dat = Split(Left$(inDate, 8), "/")
         Else
            dat = Split(Trim$(inDate), " ")
            If UBound(dat) >= 1 Then datTime = " " & Trim$(dat(1))
            dat = Split(dat(0), "/")
         End If
         If UBound(dat) <> 2 Then GoTo EXIT_STR
         tmp = val(dat(2)) + 2543 'sync with eng
         If tmp - 543 > 2075 Then tmp = tmp - 100
         If Not isValidateDate(tmp - 543, val(dat(1)), val(dat(0))) Then GoTo EXIT_STR
         d = DateSerial(tmp - 543, val(dat(1)), val(dat(0)))
   End Select
   
   
   'Convert Date to Outputformat
   Select Case outFmt
      Case dfVarDate
         If isIncludeTime Then
            DateFormat = d
         Else
            DateFormat = DateSerial(year(d), month(d), day(d))
         End If
         
      Case dfVarStrLong_ENG, dfVarStrShort_ENG
         base = IIf(outFmt = dfVarStrLong_ENG, 0, 24)
         DateFormat = day(d) & " " & lkMonth(base + month(d) - 1) & " " & year(d) & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrlong_THA, dfVarStrShort_THA
         base = IIf(outFmt = dfVarStrlong_THA, 12, 36)
         DateFormat = day(d) & " " & lkMonth(base + month(d) - 1) & " " & year(d) + 543 & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrYYYYMMDD_ENG
         DateFormat = Format(year(d), "0000") & "-" & Format$(month(d), "00") & "-" & Format$(day(d), "00") & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrDDMMYYYY_ENG
         DateFormat = Format$(day(d), "00") & "/" & Format$(month(d), "00") & "/" & Format$(year(d), "0000") & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrDDMMYYYY_THA
         DateFormat = Format$(day(d), "00") & "/" & Format$(month(d), "00") & "/" & Format$(year(d) + 543, "0000") & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrDDMMYY_ENG
         DateFormat = Format$(day(d), "00") & "/" & Format$(month(d), "00") & "/" & Right$(Format$(year(d), "0000"), 2) & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrDDMMYY_THA
         DateFormat = Format$(day(d), "00") & "/" & Format$(month(d), "00") & "/" & Right$(Format$(year(d) + 543, "0000"), 2) & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrDMYYYY_ENG
         DateFormat = day(d) & "/" & month(d) & "/" & year(d) & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrDMYYYY_THA
         DateFormat = day(d) & "/" & month(d) & "/" & (year(d) + 543) & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrDMYY_ENG
         DateFormat = day(d) & "/" & month(d) & "/" & Right$(Format(year(d), "0000"), 2) & IIf(isIncludeTime, datTime, "")
         
      Case dfVarStrDMYY_THA
         DateFormat = day(d) & "/" & month(d) & "/" & Right$(Format(year(d) + 543, "0000"), 2) & IIf(isIncludeTime, datTime, "")
   End Select
   isValidDate = True
   
BEFORE_EXIT:
   Exit Function
EXIT_STR:
   isValidDate = False
   DateFormat = ""
   Exit Function
EXIT_DATE:
   Exit Function
ErrHandle:
   Err.Raise Err.Number, ErrFmtSrc("DateFormat"), Err.Description
End Function
