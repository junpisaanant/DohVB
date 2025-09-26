Attribute VB_Name = "modDate"
Option Explicit

Private Const MODULE_NAME = "modDate"

Public Const gConstYearLimit = 2500   '  ปีพ.ศ. ที่ระบุ ต้องไม่น้อยกว่า 2500
Public Const gConstYearMax = 2642   '  ปี พ.ศ. ที่ระบุ ต้องไม่เกิน 2642   (ค.ศ. 2099)
Public ShortMonthTH(1 To 12) As String
Public LongMonthTH(1 To 12) As String
Public ShortMonthEN(1 To 12) As String
Public LongMonthEN(1 To 12) As String
Public gMonthstring(1 To 12) As String

Public Function AddDate(ByVal pDate As String, pNumber As Long) As String
On Error GoTo ErrHandle

   'ปี ค.ศ. pDate อยู่ในรูป YYYYY-MM-DD
   'AddDate ปี ค.ศ. อยู่ในรูป YYYYY-MM-DD
   '''   pDate = Val(Mid(pDate, 1, 4)) + 543 & Mid(pDate, 5, Len(pDate) - 4)
   '''   pDate = Format(DateAdd("d", pNumber, Str2Date(pDate)), "YYYY-MM-DD")
   '''   AddDate = Val(Mid(pDate, 1, 4)) - 543 & Mid(pDate, 5, Len(pDate) - 4)
   AddDate = DateToYMD(DateAdd("d", pNumber, Str2Date(pDate)))

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDate")
   Err.Raise gErrhandler.LastErrNo, "AddDate", gErrhandler.LastErrMsg
End Function

Public Function AddDays(ByVal dDate As Date, ByVal nDays As Long) As Date
   AddDays = DateAdd("d", nDays, dDate)
End Function

Public Function AddMonths(ByVal dDate As Date, ByVal nMonths As Long, Optional ByVal nDays As Long = 0) As Date
   AddMonths = DateAdd("d", nDays, DateAdd("m", nMonths, dDate))
End Function

Public Function AddWeeks(ByVal dDate As Date, ByVal nWeeks As Long, Optional ByVal nDays As Long = 0) As Date
   AddWeeks = DateAdd("d", nWeeks * 7 + nDays, dDate)
End Function

'================================================================================
'Description : Convert BC date to Eng date  ' 01/02/2547 ==> 01/02/2003
'================================================================================
Public Function BC2EngDate(ByVal sDate As String) As String
On Error GoTo ErrHandle

   Dim OutDAte As String
   Dim Y As Integer
   Dim i As Integer

   If Len(sDate) = 0 Then Exit Function
   sDate = Replace(sDate, "-", "/")
   i = InStr(sDate, "/")
   OutDAte = Format$(Left$(sDate, i - 1), "00") & "/"
   sDate = Mid$(sDate, i + 1)
   i = InStr(sDate, "/")
   OutDAte = OutDAte & Format$(Left$(sDate, i - 1), "00") & "/"
   sDate = Mid$(sDate, i + 1)
   i = InStr(sDate, " ")
   If i > 0 Then
      Y = Left$(sDate, i - 1)
      sDate = Mid$(sDate, i)
   Else
      Y = sDate
      sDate = ""
   End If
   If Y < 543 Then
      Y = 0
   Else
      Y = Y - 543
   End If
   BC2EngDate = OutDAte & Y & sDate

   Exit Function
ErrHandle:
   BC2EngDate = ""
   Call gErrhandler.LogError("modDate", "BC2EngDate")
End Function

'================================================================================
'Description : Convert user date to BC date
'================================================================================
Public Function BCDate(ByVal sDate As String) As String
On Error GoTo ErrHandle

   Dim OutDAte As String
   Dim Y As Integer
   Dim i As Integer

   If Len(sDate) = 0 Then Exit Function
   sDate = Replace(sDate, "-", "/")
   i = InStr(sDate, "/")
   OutDAte = Format$(Left$(sDate, i - 1), "00") & "/"
   sDate = Mid$(sDate, i + 1)
   i = InStr(sDate, "/")
   OutDAte = OutDAte & Format$(Left$(sDate, i - 1), "00") & "/"
   sDate = Mid$(sDate, i + 1)
   i = InStr(sDate, " ")
   If i > 0 Then
      Y = Left$(sDate, i - 1)
      sDate = Mid$(sDate, i)
   Else
      Y = sDate
      sDate = ""
   End If
   'If Abs(Y - Year(Now)) < 271 Then Y = Y + 543
   Y = Y + 543
   BCDate = OutDAte & Y & sDate
   Exit Function

ErrHandle:
   BCDate = ""
   Call gErrhandler.LogError("modDate", "BCDate")
End Function

'================================================================================
' Description : Convert ShortMothDate format to Internal date.
' Format                DD?MMM?YYYY?hh?mm?ss > YYYY-MM-DD-hh:mm:ss
'                            DD?MMM?YYYY                     > YYYY-MM-DD-00:00:00
' Remark               MMM = "Jan"   After Convert "Jan" = "01"
' Example             20?Jan?2002 > 2002-01-20-00:00:00
'                                                                                                                                     Create By Ching
'================================================================================

Public Function CEngShortDate_InternalDate(ByVal s As String, Optional Notime As Boolean = False) As String
On Error GoTo ErrHandle

   Dim i As Byte
   Dim OutDAte As String
   Dim m_sMonthEN As String
   Dim m_lMonth As Long
   Dim yy As Integer
   Dim dd As String
   Dim sTime As String
   
   s = Trim(s)
   If Len(s) = 0 Then Exit Function
   
   Call InitializeDateData
   If Len(s) = 11 Then
      s = s & " 00:00:00"
   End If
   m_sMonthEN = Mid$(s, 4, 3)
   
   For i = 1 To 12
      If ShortMonthEN(i) = m_sMonthEN Then
         m_lMonth = i
         Exit For
      End If
   Next i
   
   m_sMonthEN = "0" & Trim(str(m_lMonth))
   
   dd = Left$(s, 2)
   
   OutDAte = val(Mid$(s, 8, 4)) & "-" & Right(m_sMonthEN, 2) & "-" & dd
   sTime = Trim$(Mid$(s, 12, 21))
   If Len(sTime) Then
      If Not Notime Then
         OutDAte = OutDAte & " " & sTime
      End If
   End If
   CEngShortDate_InternalDate = OutDAte

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CEngShortDate_InternalDate")
   Err.Raise gErrhandler.LastErrNo, "CEngShortDate_InternalDate", gErrhandler.LastErrMsg
End Function

Public Function CEngShortDate_PERIOD(ByVal s As String) As String
On Error GoTo ErrHandle

   Dim i As Byte
   Dim OutDAte As String
   Dim m_sMonthEN As String
   Dim m_lMonth As Long
   Dim yy As Integer
   Dim dd As String
   Dim sTime As String
   
   s = Trim(s)
   If Len(s) = 0 Then Exit Function
   
   Call InitializeDateData
   m_sMonthEN = Mid$(s, 4, 3)
   For i = 1 To 12
      If ShortMonthEN(i) = m_sMonthEN Then
         m_lMonth = i
         Exit For
      End If
   Next i
   m_sMonthEN = "0" & Trim(str(m_lMonth))
   OutDAte = val(Mid$(s, 8, 4)) & Right(m_sMonthEN, 2)
   CEngShortDate_PERIOD = Format$(OutDAte, "000000")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CEngShortDate_PERIOD")
   Err.Raise gErrhandler.LastErrNo, "CEngShortDate_PERIOD", gErrhandler.LastErrMsg
End Function

Public Function CInternalToThaiLongDate(data As String) As String
On Error GoTo ErrHandle

   Dim tmp As String
   data = ThaiDate(data)
   tmp = Left$(data, 2)
   tmp = val(tmp) & " " & LongMonthTH(val(Mid$(data, 4, 2))) & " " & Mid(data, 7)
   CInternalToThaiLongDate = tmp

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CInternalToThaiLongDate")
   Err.Raise gErrhandler.LastErrNo, "CInternalToThaiLongDate", gErrhandler.LastErrMsg
End Function

Public Function CThaiLongToMonthNumber(ByVal s As String) As String
On Error GoTo ErrHandle

   Dim i As Integer

   If Trim$(s) <> "" Then
      For i = 1 To 12
         If Trim$(LongMonthTH(i)) = Trim$(s) Then
            CThaiLongToMonthNumber = i
            Exit For
         End If
      Next
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CEngShortMonth")
   Err.Raise gErrhandler.LastErrNo, "CEngShortMonth", gErrhandler.LastErrMsg
End Function

Public Function CThaiShortDate_InternalDate(ByVal s As String, Optional Notime As Boolean = False) As String
On Error GoTo ErrHandle

   Dim i As Long
   Dim pTemp As String
   Dim dd As String
   Dim mm As String
   Dim yyyy As String
   Dim m_lMonth As Long
   Dim OutTime As String
   Dim OutDAte As String
   
   s = Trim$(s)
   
   If Len(s) = 0 Then
      CThaiShortDate_InternalDate = ""
      Exit Function
   End If
   
   If Len(s) <= 13 Then
      OutTime = "00:00:00"
      pTemp = Trim$(s)
   Else
      OutTime = Right(s, 8)
      pTemp = Mid$(Trim$(s), 1, Len(s) - 8)
   End If
   
   dd = Format(val(Mid$(pTemp, 1, 2)), "00")
   
   pTemp = Trim$(Mid$(pTemp, Len(dd) + 1, Len(pTemp)))
   Call InitializeDateData
   For i = 1 To 12
      If InStr(1, pTemp, ShortMonthTH(i)) <> 0 Then
         m_lMonth = i
         Exit For
      End If
   Next i
   
   yyyy = val(Replace(pTemp, ShortMonthTH(m_lMonth), "")) - 543
   
   OutDAte = yyyy & "-" & Format(m_lMonth, "00") & "-" & Format(dd, "00")

   If Not Notime Then
      OutDAte = OutDAte & " " & OutTime
   End If
   
   CThaiShortDate_InternalDate = OutDAte

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CThaiShortDate_InternalDate")
   Err.Raise gErrhandler.LastErrNo, "CThaiShortDate_InternalDate", gErrhandler.LastErrMsg
End Function

Public Function ConvertStringDateToFormat(pDate As String)
On Error GoTo ErrHandle

   Dim i As Long
   Dim pMonth As Long
   For i = 0 To 12
      If gMonthstring(i) = Mid(pDate, 4, 3) Then
         pMonth = i
         Exit For
      End If
   Next i
   ConvertStringDateToFormat = Mid(pDate, 8, 4) & "-" & pMonth & "-" & Mid(pDate, 1, 2)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertStringDateToFormat")
   Err.Raise gErrhandler.LastErrNo, "ConvertStringDateToFormat", gErrhandler.LastErrMsg
End Function

Public Function DateCompare(ByVal sDateFrom As Variant, ByVal sDateTo As Variant, Optional ByVal Interval As String = "d") As Long
On Error GoTo ErrHandle

   Dim Date1 As Date
   Dim Date2 As Date
   '##### Compare DD/MM/YYYY <=> DD/MM/YYYY   เช่น  02/01/2547 <=> 02/01/2547
   'return 0    sDateFrom = sDateTo
   'return < 0  sDateFrom > sDateTo
   'return > 0  sDateFrom < sDateTo
   If Len(sDateFrom) = 0 Then Exit Function
   If Len(sDateTo) = 0 Then Exit Function
   sDateFrom = DateDMY2YMD(sDateFrom)
   sDateTo = DateDMY2YMD(sDateTo)
   Date1 = DateSerial(Left$(sDateFrom, 4), Mid$(sDateFrom, 6, 2), Mid$(sDateFrom, 9, 2))
   Date2 = DateSerial(Left$(sDateTo, 4), Mid$(sDateTo, 6, 2), Mid$(sDateTo, 9, 2))
   DateCompare = DateDiff(Interval, Date1, Date2)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DateCompare")
   Err.Raise gErrhandler.LastErrNo, "DateCompare", gErrhandler.LastErrMsg
End Function

Public Function DateDMY2YMD(ByVal pDate As String) As String
On Error GoTo ErrHandle

   Dim pData As String
   Dim lYear As Long, lMonth As Long, lDay As Long

   'Convert DD/MM/YYYY ==> YYYY-MM-DD  As 01/02/2547 ==> 2004-02-01

   If pDate = gConstMskDate Or pDate = "" Then
      DateDMY2YMD = ""
      GoTo BEFORE_EXIT
   ElseIf Not Validate_Date(pDate, True, , , False, False) Then
      '   Err.Raise vbObjectError, , "Invalid date [" & pDate & "]"
   End If

   pData = BC2EngDate(pDate)

   lYear = val(Right$(pData, 4))
   lMonth = val(Mid(pData, 4, 2))
   lDay = val(Left$(pData, 2))

   DateDMY2YMD = Format$(lYear, "0000") & "-" & Format$(lMonth, "00") & "-" & Format$(lDay, "00")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DateDMY2YMD")
   Err.Raise gErrhandler.LastErrNo, "DateDMY2YMD", gErrhandler.LastErrMsg
End Function

'==== Date Calcuation ====
Public Function DateToYMD(ByVal dDate As Date) As String
   DateToYMD = Format(YEAR(dDate), "0000") & "-" & Format(month(dDate), "00") & "-" & Format(day(dDate), "00")
End Function

'test DifferentDate not use
Public Function DifferentDate_NotUse(ByVal pDate As String) As Long
On Error GoTo ErrHandle

   'ปี ค.ศ. pDate อยู่ในรูป YYYYY-MM-DD
   Dim p_Now As String
   p_Now = Format(Now, "YYYY-MM-DD")
   
   If Mid(p_Now, 1, 4) < val(gConstYearLimit) Then
      DifferentDate_NotUse = DateDiff("d", pDate, p_Now)
   Else
      pDate = val(Mid(pDate, 1, 4)) + 543 & Mid(pDate, 5, Len(pDate) - 4)
      DifferentDate_NotUse = DateDiff("d", pDate, p_Now)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DifferentDate_NotUse")
   Err.Raise gErrhandler.LastErrNo, "DifferentDate_NotUse", gErrhandler.LastErrMsg
End Function

'================================================================================
' Description : Convert internal date to Engdate
'================================================================================
Public Function EngDate(ByVal s As String) As String
On Error GoTo ErrHandle

   EngDate = UserDate(s)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EngDate")
   Err.Raise gErrhandler.LastErrNo, "EngDate", gErrhandler.LastErrMsg
End Function

'================================================================================
' Description : Convert internal date to Engdate
' Result : 03 October 2002 16:57:32
'================================================================================
Public Function EngLongDate(ByVal s As String) As String
On Error GoTo ErrHandle

   Call InitializeDateData
   EngLongDate = CEngDate(s, LongMonthEN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EngLongDate")
   Err.Raise gErrhandler.LastErrNo, "EngLongDate", gErrhandler.LastErrMsg
End Function

Public Function EngShortDate(ByVal s As String) As String
On Error GoTo ErrHandle

   s = Trim(s)
   If Len(s) = 0 Then Exit Function
   EngShortDate = CEngDate(s, ShortMonthEN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EngShortDate")
   Err.Raise gErrhandler.LastErrNo, "EngShortDate", gErrhandler.LastErrMsg
End Function

Public Function EngShortDate2(ByVal s As String) As String
On Error GoTo ErrHandle

   ' ปี พ.ศ  2545-10-10  ต้องเปลี่ยนเป็น 2002-10-10
   Dim temp As String
   If Len(s) = 0 Then Exit Function
   temp = s
   s = Left(temp, 4) - 543 & Right(temp, 6)
   EngShortDate2 = CEngDate(s, ShortMonthEN)
   '   EngShortDate = CEngDate(s, gMonthstring)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EngShortDate2")
   Err.Raise gErrhandler.LastErrNo, "EngShortDate2", gErrhandler.LastErrMsg
End Function

Public Function GetDaysInBetween(ByVal dDateFrom As Date, ByVal dDateTo As Date) As Long
   GetDaysInBetween = DateDiff("d", dDateFrom, dDateTo)
End Function

Public Function GetDaysInMonth(ByVal dDate As Date) As Long
   GetDaysInMonth = GetDaysInMonthYM(YEAR(dDate), month(dDate))
End Function

Public Function GetDaysInMonthYM(ByVal iyear As Long, ByVal iMonth As Long) As Long
   Dim d1 As Date
   Dim d2 As Date
   d1 = DateSerial(iyear, iMonth, 1)
   d2 = DateSerial(iyear, iMonth + 1, 1)
   GetDaysInMonthYM = DateDiff("d", d1, d2)
End Function

Public Function GetLastDateOfMonth(ByVal pMM As String, ByVal pYYYY As String, Optional ByVal isBudgetYear As Boolean = False) As String
On Error GoTo ErrHandle

   Dim data() As String
   Dim lastDate As Date
   If isBudgetYear And Int(pMM) >= 10 Then
      pYYYY = Int(pYYYY) - 1
   End If
   
   pYYYY = CInt(pYYYY) - 543
   lastDate = DateSerial(Int(pYYYY), Int(pMM) + 1, 0)
         
   GetLastDateOfMonth = Format$(YEAR(lastDate), "0000") & "-" & Format$(month(lastDate), "00") & "-" & Format$(day(lastDate), "00")
      
BEFORE_EXIT:
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLastDateOfMonth")
   Err.Raise gErrhandler.LastErrNo, "GetLastDateOfMonth", gErrhandler.LastErrMsg
End Function

'===== (13/02/2561) ยกเลิกใช้งานเนื่องจาก คิดวันชนวันเพื่อนับเดือน ไม่ถูกต้อง ให้ไปใช้ GetMonthsInBetweenFromCalRent แทน
'Public Function GetMonthsInBetween(ByVal dDateFrom As Date, ByVal dDateTo As Date, Optional ByRef nOutMonths As Long = 0, Optional ByRef nOutDays As Long = 0, Optional ByRef nOutTotalDays As Long = 0) As Double
'   Dim dTmp As Date
'   Dim nDays As Long
'   Dim bMinus As Boolean
'   nOutMonths = 0
'   nOutDays = 0
'   nOutTotalDays = 0
'   If dDateFrom > dDateTo Then
'      bMinus = True
'      dTmp = dDateFrom
'      dDateFrom = dDateTo
'      dDateTo = dTmp
'   End If
'   Do While dDateFrom < dDateTo
'      nDays = GetDaysInMonth(dDateFrom)
'      dTmp = dDateFrom + nDays
'      If dTmp <= dDateTo Then
'         GetMonthsInBetween = GetMonthsInBetween + 1
'         nOutMonths = nOutMonths + 1
'         nOutTotalDays = nOutTotalDays + nDays
'         dDateFrom = dTmp
'      Else
'         nOutDays = GetDaysInBetween(dDateFrom, dDateTo)
'         GetMonthsInBetween = GetMonthsInBetween + nOutDays / nDays
'         nOutTotalDays = nOutTotalDays + nOutDays
'         Exit Do
'      End If
'   Loop
'   If bMinus Then
'      nOutMonths = -nOutMonths
'      nOutDays = -nOutDays
'      nOutTotalDays = -nOutTotalDays
'      GetMonthsInBetween = -GetMonthsInBetween
'   End If
'End Function

Public Function GetMonthsInBetweenFromCalRent(ByVal sDateFrom As String, ByRef sDateTo As String, ByRef nMonths As Long, ByRef nDays As Long, Optional ByRef nOutTotalDays As Long = 0) As Double
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim rentTime As Double
Dim dDateFrom As Date
Dim dDateTo As Date
   
   pSASD_In = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TYPE_CODE", "M") Then GoTo BEFORE_EXIT
   
   'sDate = modDate.DateToYMD(dDateFrom)
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_FROM_DATE", sDateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TO_DATE", sDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_MONTHS", nMonths) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_DAYS", nDays) Then GoTo BEFORE_EXIT
         
   'sDate = modDate.DateToYMD(dDateTo)
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TO_DATE", sDateTo) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_CalRentTime", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If val(gSASc.SASDGetValue(pSASD_Out, "RET_CODE")) <> 0 Then GoTo BEFORE_EXIT
   
   sDateTo = gSASc.SASDGetValue(pSASD_Out, "RENT_DATE_TO")
   nMonths = val(gSASc.SASDGetValue(pSASD_Out, "RENT_MONTHS"))
   nDays = val(gSASc.SASDGetValue(pSASD_Out, "RENT_DAYS"))
   rentTime = val(gSASc.SASDGetValue(pSASD_Out, "RENT_TIMES"))
   
   dDateFrom = modDate.Str2Date(sDateFrom)
   dDateTo = modDate.Str2Date(sDateTo)
   nOutTotalDays = GetDaysInBetween(dDateFrom, dDateTo + 1)
   
   GetMonthsInBetweenFromCalRent = rentTime

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Call gErrhandler.LogError(MODULE_NAME, "GetMonthsInBetweenFromCalRent")
   Err.Raise gErrhandler.LastErrNo, "GetMonthsInBetweenFromCalRent", gErrhandler.LastErrMsg
End Function

Public Function GetWeeksInBetween(ByVal dDateFrom As Date, ByVal dDateTo As Date, Optional ByRef nOutWeeks As Long = 0, Optional ByRef nOutDays As Long = 0, Optional ByRef nOutTotalDays As Long = 0) As Double
   nOutTotalDays = GetDaysInBetween(dDateFrom, dDateTo)
   nOutWeeks = nOutTotalDays \ 7
   nOutDays = nOutTotalDays - nOutWeeks * 7
   GetWeeksInBetween = nOutWeeks + nOutDays / 7
End Function

Public Sub InitializeDateData()
On Error GoTo ErrHandle

   ShortMonthTH(1) = "ม.ค."
   ShortMonthTH(2) = "ก.พ."
   ShortMonthTH(3) = "มี.ค."
   ShortMonthTH(4) = "เม.ย."
   ShortMonthTH(5) = "พ.ค."
   ShortMonthTH(6) = "มิ.ย."
   ShortMonthTH(7) = "ก.ค."
   ShortMonthTH(8) = "ส.ค."
   ShortMonthTH(9) = "ก.ย."
   ShortMonthTH(10) = "ต.ค."
   ShortMonthTH(11) = "พ.ย."
   ShortMonthTH(12) = "ธ.ค."
   LongMonthTH(1) = "มกราคม"
   LongMonthTH(2) = "กุมภาพันธ์"
   LongMonthTH(3) = "มีนาคม"
   LongMonthTH(4) = "เมษายน"
   LongMonthTH(5) = "พฤษภาคม"
   LongMonthTH(6) = "มิถุนายน"
   LongMonthTH(7) = "กรกฎาคม"
   LongMonthTH(8) = "สิงหาคม"
   LongMonthTH(9) = "กันยายน"
   LongMonthTH(10) = "ตุลาคม"
   LongMonthTH(11) = "พฤศจิกายน"
   LongMonthTH(12) = "ธันวาคม"
   ShortMonthEN(1) = "Jan"
   ShortMonthEN(2) = "Feb"
   ShortMonthEN(3) = "Mar"
   ShortMonthEN(4) = "Apr"
   ShortMonthEN(5) = "May"
   ShortMonthEN(6) = "Jun"
   ShortMonthEN(7) = "Jul"
   ShortMonthEN(8) = "Aug"
   ShortMonthEN(9) = "Sep"
   ShortMonthEN(10) = "Oct"
   ShortMonthEN(11) = "Nov"
   ShortMonthEN(12) = "Dec"
   LongMonthEN(1) = "January"
   LongMonthEN(2) = "February"
   LongMonthEN(3) = "March"
   LongMonthEN(4) = "Apirl"
   LongMonthEN(5) = "May"
   LongMonthEN(6) = "June"
   LongMonthEN(7) = "July"
   LongMonthEN(8) = "August"
   LongMonthEN(9) = "September"
   LongMonthEN(10) = "October"
   LongMonthEN(11) = "November"
   LongMonthEN(12) = "December"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitializeDateData")
   Err.Raise gErrhandler.LastErrNo, "InitializeDateData", gErrhandler.LastErrMsg
End Sub

Public Function Internal2THShortDate(sDate As String) As String
On Error GoTo ErrHandle

   Dim pData() As String
   
   pData = Split(sDate, "-")
   
   Internal2THShortDate = pData(2) & " " & ShortMonthTH(val(pData(1))) & val(pData(0)) + 543
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Internal2THShortDate")
   Err.Raise gErrhandler.LastErrNo, "Internal2THShortDate", gErrhandler.LastErrMsg
End Function

'================================================================================
' Description : Convert user input date to internal format.
'               d/m/yyyy h:m:s -> YYYY-MM-DD HH:MM:SS
'================================================================================
Public Function InternalDate(ByVal DateIn As Variant, Optional ByVal bDateOnly As Boolean = False) As String
On Error GoTo ErrHandle

   Dim sDate As String
   Dim sTime As String
   Dim yy As Long
   Dim s() As String
   
   ' Validate date
   If (VarType(DateIn) = vbDate) Then
      sDate = Format$(day(DateIn), "00") & "-" & _
         Format$(month(DateIn), "00") & "-" & _
         Format$(YEAR(DateIn), "0000")
   ElseIf (VarType(DateIn) = vbString) Then
      If Len(DateIn) = 0 Then Exit Function
      sDate = Replace(Left$(DateIn, 10), "/", "-")
      ' Check date format
      If Not (sDate Like "####-##-##") Then
         sDate = BCDate(sDate)
         If Not Validate_Date(sDate, True, , , False, False) Then
            Err.Raise vbObjectError, , "Invalid date [" & DateIn & "]"
         End If
         'If Not IsDate(sDate) Then
         '   Err.Raise vbObjectError, , "Invalid date [" & DateIn & "]"
         'End If
         sDate = BC2EngDate(sDate)
         s = Split(sDate, "/")
         If s(1) > 12 Then
            Err.Raise vbObjectError, , "Invalid date [" & DateIn & "]"
         End If
         If Len(s(2)) <> 4 Then
            Err.Raise vbObjectError, , "Year format must be 'YYYY' [" & DateIn & "]"
         End If
         sDate = s(2) & "-" & Format$(s(1), "00") & "-" & Format$(s(0), "00")
      End If
   Else
      Err.Raise 13
   End If
   
   If bDateOnly Then
      InternalDate = sDate
   Else
      sTime = Format(DateIn, " HH:MM:SS")
      'If sTime = " 00:00:00" Then sTime = ""
      
      ' Check year
      yy = val(Left$(sDate, 4))
      '   If yy - year(Now) > 271 Then
      '      yy = yy - 543
      '      Mid$(sDate, 1, 4) = Format$(yy, "0000")
      '   End If
      ' That's all OK!
      InternalDate = sDate & sTime
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InternalDate")
   Err.Raise gErrhandler.LastErrNo, "InternalDate", gErrhandler.LastErrMsg
End Function

Public Function Str2Date(pStr As String) As Date
On Error GoTo ErrHandle

   Dim pStrDate As String
   Dim pStrTime As String
   Dim lYear As Long
   Dim lMonth As Long
   Dim lDay As Long
   Dim lHour As Long
   Dim lMinute As Long
   Dim lSecond As Long
  
   If Len(pStr) > 12 Then
      pStrDate = Left(pStr, 10)
      pStrTime = Mid$(pStr, 12)
   ElseIf Len(pStr) = 10 Then
      pStrDate = pStr
   End If
   
   If pStrDate Like "####-##-##" Then
      lYear = val(Left$(pStrDate, 4))
      lMonth = val(Mid$(pStrDate, 6, 2))
      lDay = val(Mid$(pStrDate, 9, 2))
   ElseIf pStr Like "##/##/####" Then
      lYear = val(Mid$(pStrDate, 7, 4))
      lMonth = val(Mid$(pStrDate, 4, 2))
      lDay = val(Left$(pStrDate, 2))
      If lYear >= gConstYearLimit Then
         lYear = lYear - 543
      End If
   End If
   
   If pStrTime Like "##:##:##" Then
      lHour = val(Left$(pStrTime, 2))
      lMinute = val(Mid$(pStrTime, 4, 2))
      lSecond = val(Mid$(pStrTime, 7, 2))
   End If
   
   Str2Date = DateSerial(lYear, lMonth, lDay) + TimeSerial(lHour, lMinute, lSecond)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Str2Date")
   Err.Raise gErrhandler.LastErrNo, "Str2Date", gErrhandler.LastErrMsg
End Function

'================================================================================
' Description : Convert internal date to Thaidate  '2004-01-02 ==>  02/01/2547
'================================================================================
Public Function ThaiDate(ByVal s As String, Optional ByVal DateOnly As Boolean = False, Optional ByVal isReturnConstWhenNull As Boolean = False) As String
On Error GoTo ErrHandle

   ThaiDate = UserDateToThai(s, DateOnly)
   
   If isReturnConstWhenNull Then
      If Len(ThaiDate) = 0 Then
         ThaiDate = gConstMskDate
      End If
   End If
   
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ThaiDate")
End Function

'================================================================================
' Description : Convert internal date to Thaidate  '2004-01-02 ==>  02/01/47
'================================================================================

Public Function ThaiDate_Shot(ByVal s As String, Optional ByVal DateOnly As Boolean = False) As String
On Error GoTo ErrHandle

   ThaiDate_Shot = UserDateToThai_shot(s, DateOnly)

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ThaiDate_Shot")
End Function

Public Function ThaiLongDate(ByVal s As String) As String
On Error GoTo ErrHandle

   ThaiLongDate = CThaiDate(s, LongMonthTH)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ThaiLongDate")
End Function

Public Function ThaiShortDate(ByVal s As String) As String
On Error GoTo ErrHandle

   ThaiShortDate = CThaiDate(s, ShortMonthTH)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ThaiShortDate")
End Function

Public Function ThaiShortDateShortYear(ByVal s As String) As String
On Error GoTo ErrHandle

   ThaiShortDateShortYear = CThaiDateShortYear(s, ShortMonthTH)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ThaiShortDateShortYear")
End Function

'================================================================================
' Description : Convert internal format to user input date.
'               YYYY-MM-DD HH:MM:SS -> d/m/yyyy h:m:s
'================================================================================
Public Function UserDate(ByVal sDate As String, Optional ByVal DateOnly As Boolean, Optional ByVal ToYearThai As Boolean) As String
On Error GoTo ErrHandle

   Dim OutDAte As String
   Dim sTime As String
   
   If Len(sDate) < 10 Then
      UserDate = sDate
      Exit Function
   End If
   sTime = Trim$(Mid$(sDate, 12))
   If ToYearThai Then
      OutDAte = Mid$(sDate, 9, 2) & "/" & Mid$(sDate, 6, 2) & "/" & CInt(Left$(sDate, 4))
      OutDAte = BCDate(OutDAte)
   Else
      OutDAte = Mid$(sDate, 9, 2) & "/" & Mid$(sDate, 6, 2) & "/" & CInt(Left$(sDate, 4))
   End If
   If Not DateOnly Then
      If Len(sTime) Then
         OutDAte = OutDAte & " " & sTime
      End If
   End If
   UserDate = OutDAte

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserDate")
   Err.Raise gErrhandler.LastErrNo, "UserDate", gErrhandler.LastErrMsg
End Function

'================================================================================
' Description : Convert internal format to user input date.
'               YYYY-MM-DD HH:MM:SS Year Eng -> DD/MM/YYYY HH:MM:SS  'Year Thai
'               YYYY/MM/DD HH:MM:SS Year Eng -> DD/MM/YYYY HH:MM:SS  'Year Thai
'================================================================================
Public Function UserDateToThai(ByVal sDate As String, Optional ByVal DateOnly As Boolean) As String
On Error GoTo ErrHandle

   Dim OutDAte As String
   Dim sTime As String

   If Len(sDate) < 10 Then
      UserDateToThai = sDate
      Exit Function
   End If
   sTime = Trim$(Mid$(sDate, 12))
   OutDAte = Mid$(sDate, 9, 2) & "/" & Mid$(sDate, 6, 2) & "/" & CInt(Left$(sDate, 4))
   OutDAte = BCDate(OutDAte)
   If Not DateOnly Then
      If Len(sTime) Then
         OutDAte = OutDAte & " " & sTime
      End If
   End If
   UserDateToThai = OutDAte

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserDateToThai")
   Err.Raise gErrhandler.LastErrNo, "UserDateToThai", gErrhandler.LastErrMsg
End Function

Public Function UserDateToThai_shot(ByVal sDate As String, Optional ByVal DateOnly As Boolean) As String
On Error GoTo ErrHandle

   Dim OutDAte As String
   Dim sTime As String

   If Len(sDate) < 10 Then
      UserDateToThai_shot = sDate
      Exit Function
   End If
   sTime = Trim$(Mid$(sDate, 12))
   OutDAte = Mid$(sDate, 9, 2) & "/" & Mid$(sDate, 6, 2) & "/" & CInt(Left$(sDate, 4))
   OutDAte = BCDate(OutDAte)
   OutDAte = Left$(OutDAte, 6) & Right$(OutDAte, 2)
   If Not DateOnly Then
      If Len(sTime) Then
         OutDAte = OutDAte & " " & sTime
      End If
   End If
   UserDateToThai_shot = OutDAte

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserDateToThai_shot")
   Err.Raise gErrhandler.LastErrNo, "UserDateToThai_shot", gErrhandler.LastErrMsg
End Function

Public Function ValidateDateFromTo(pUserDateFrom As String, pUserDateTo As String, pStr1 As String, pStr2 As String, Optional ChkOverSYSDATE As Boolean = True, Optional bShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle

   ValidateDateFromTo = False
      
   If pUserDateTo <> gConstMskDate Then
      If Not Validate_Date(pUserDateTo, True, , pStr2, True, ChkOverSYSDATE) Then GoTo BEFORE_EXIT

      If Not Validate_Date(pUserDateFrom, True, , pStr1, , ChkOverSYSDATE) Then GoTo BEFORE_EXIT
         
      If DateCompare(pUserDateFrom, pUserDateTo) < 0 Then
         If bShowMsg Then
            Call GetResMsg(0, "ข้อมูล" & pStr1 & "มากกว่า" & pStr2 & "โปรดระบุใหม่" _
               , , vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateDateFromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDateFromTo")
   Err.Raise gErrhandler.LastErrNo, "ValidateDateFromTo", gErrhandler.LastErrMsg
End Function

Public Function ValidateDateRange(pUserDateFrom As String, pUserDateTo As String, pStr1 As String, pStr2 As String) As Boolean
On Error GoTo ErrHandle

   ValidateDateRange = False
      
   If Not Validate_Date(pUserDateFrom, , , pStr1, , False) Then GoTo BEFORE_EXIT
      
   If pUserDateTo <> gConstMskDate Then
      
      If Not Validate_Date(pUserDateTo, , , pStr2, , False) Then GoTo BEFORE_EXIT
         
      If pUserDateFrom = gConstMskDate Then
         MsgBox GetMsg(Missing_Data, pStr1), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
         
      If DateCompare(pUserDateFrom, pUserDateTo) < 0 Then
         Call GetResMsg(0, "ข้อมูล" & pStr1 & " มากกว่า " & pStr2 & " โปรดระบุใหม่" _
            , , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateDateRange = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDateFromTo")
   Err.Raise gErrhandler.LastErrNo, "ValidateDateFromTo", gErrhandler.LastErrMsg
End Function

'------ Date is only 8 chars >> 20/12/2003
'------ Change to Validate_MaskEd_Date  >> 27/01/2011
Public Function Validate_Date(ByVal pData As String, Optional ByVal isRequire As Boolean, Optional pReturnDate As Date, Optional ByVal pCaption As String, Optional ByVal showErrMsg As Boolean = True, Optional ByVal isCheckOverSysDate As Boolean = True) As Boolean
On Error GoTo ErrHandle

   '#### Old Validate_Date ### 27/01/2011
   '   Dim lYear As Long, lMonth As Long, lDay As Long

   '   If InStr(pData, "_") <> 0 Then
   '      GoTo BEFORE_EXIT
   '   End If
   '   lYear = val(Right$(pData, 4))
   '   lMonth = val(mID(pData, 4, 2))
   '   lDay = val(Left$(pData, 2))
   '   If lYear >= val(gConstYearLimit) Then lYear = lYear - 543
   '   pReturnDate = DateSerial(lYear, lMonth, lDay)
   '   If lYear <> year(pReturnDate) Or lMonth <> month(pReturnDate) Or lDay <> day(pReturnDate) Then
   '      Exit Function
   '   End If
   '#####################
   Dim lYear As Long, lMonth As Long, lDay As Long
   Dim gCurrentDate As String
   Dim Date1 As Date
   Dim Date2 As Date
   Dim sDate1 As String
   Dim sDate2 As String

   Validate_Date = False

   If Not isRequire Then
      If Trim$(pData) = gConstMskDate Or Trim$(pData) = "" Then Validate_Date = True: GoTo BEFORE_EXIT
   Else
      If Trim$(pData) = gConstMskDate Or Trim$(pData) = "" Then
         If showErrMsg Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   pData = Trim$(pData)
   If InStr(pData, "_") <> 0 Then
      If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   lYear = val(Right$(pData, 4))
   lMonth = val(Mid(pData, 4, 2))
   lDay = val(Left$(pData, 2))
   
   If val(lYear) < val(gConstYearLimit) Then
      If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ. ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(lYear) > val(gConstYearMax) Then
      If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ. ไม่มากกว่า " & gConstYearMax & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(lMonth) < 1 Or val(lMonth) > 12 Then
      If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY เดือน ต้องอยู่ระหว่าง 1 - 12]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Select Case val(lMonth)
         Case 1, 3, 5, 7, 8, 10, 12    'เดือนที่มี 31 วัน
            If val(lDay) < 1 Or val(lDay) > 31 Then
               If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 31]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         Case 4, 6, 9, 11                   'เดือนที่มี 30 วัน
            If val(lDay) < 1 Or val(lDay) > 30 Then
               If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 30]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         Case 2                                  'เดือนกุมภาพันธ์
            If val(lYear) Mod 4 = 3 Then
               If val(lDay) < 1 Or val(lDay) > 29 Then
                  If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 29]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            Else
               If val(lDay) < 1 Or val(lDay) > 28 Then
                  If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 28]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            End If
      End Select

   End If
   
   If isCheckOverSysDate Then
      'วันที่ปัจจุบัน (พ.ศ.)
      gCurrentDate = (Left$(gCurrentDateTime, 10))
      
      sDate1 = DateDMY2YMD(pData)
      sDate2 = gCurrentDate
      
      Date1 = DateSerial(Left$(sDate1, 4), Mid$(sDate1, 6, 2), Mid$(sDate1, 9, 2))
      Date2 = DateSerial(Left$(sDate2, 4), Mid$(sDate2, 6, 2), Mid$(sDate2, 9, 2))
      
      If DateDiff("d", Date1, Date2) < 0 Then
         If showErrMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วันที่ต้องไม่มากกว่าวันที่ปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   'For ReturnDate as Eng Year
   lYear = lYear - 543
   pReturnDate = DateSerial(lYear, lMonth, lDay)
   
   If lYear <> YEAR(pReturnDate) Or lMonth <> month(pReturnDate) Or lDay <> day(pReturnDate) Then
      GoTo BEFORE_EXIT
   End If

   Validate_Date = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date")
   Err.Raise gErrhandler.LastErrNo, "Validate_Date", gErrhandler.LastErrMsg
End Function

Public Function Validate_Date_MaskEd(ByVal MskEd As MaskEdBox, ByVal pCaption As String, Optional ByVal isRequire As Boolean = True, Optional ByVal BUDGETYEAR As String = "") As Boolean
On Error GoTo ErrHandle

   Dim lYear As Long, lMonth As Long, lDay As Long

   Validate_Date_MaskEd = False

   If Not Validate_Date(MskEd.Text, isRequire, , pCaption) Then
      GoTo BEFORE_EXIT
   End If
   
   Validate_Date_MaskEd = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date_MaskEd")
   Err.Raise gErrhandler.LastErrNo, "Validate_Date_MaskEd", gErrhandler.LastErrMsg
End Function

Public Function Validate_InYearMonthRoom(pYear As String, pMonth As String, pDate As String) As Boolean
On Error GoTo ErrHandle
   Dim strYYYYMM_start As String, strYYYYMM_end As String
   Dim lDayInMonth As Long
   
   lDayInMonth = modDate.GetDaysInMonthYM(val(pYear), val(pMonth))
   If val(pMonth) >= 10 And val(pMonth) <= 12 Then
      pYear = CStr(val(pYear) - 1)
   End If
   strYYYYMM_start = "01/" & pMonth & "/" & pYear
   strYYYYMM_end = lDayInMonth & "/" & pMonth & "/" & pYear
   
   If DateCompare(DateDMY2YMD(pDate), DateDMY2YMD(strYYYYMM_start)) < 0 Or _
      DateCompare(DateDMY2YMD(pDate), DateDMY2YMD(strYYYYMM_end)) > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Validate_InYearMonthRoom = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_InYearMonthRoom")
   Err.Raise gErrhandler.LastErrNo, "Validate_InYearMonthRoom", gErrhandler.LastErrMsg
End Function

'------ Convert Date and Time >> 01/12/2003 08:15:59 >> 20031201081559
'------ Cannot Validate Date and Time
Public Function svInternalDate(ByVal pDate As String) As String
On Error GoTo ErrHandle

   Dim TempDate As String
   If Len(pDate) = 10 Then
      TempDate = Mid$(pDate, 7, 4) & Mid(pDate, 4, 2) & Left$(pDate, 2)
   ElseIf Len(pDate) = 19 Then
      TempDate = Mid$(pDate, 7, 4) & Mid(pDate, 4, 2) & Left$(pDate, 2) & Mid(pDate, 12, 2) & Mid(pDate, 15, 2) & Mid(pDate, 18, 2)
   End If
   If val(TempDate) = 0 Then
      TempDate = ""
   End If
   svInternalDate = TempDate

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "svInternalDate")
   Err.Raise gErrhandler.LastErrNo, "svInternalDate", gErrhandler.LastErrMsg
End Function

'------ Convert Time >> 08:15:59 >> 081559
'------ Cannot Validate and Time
Public Function svInternalTime(ByVal pTime As String) As String
On Error GoTo ErrHandle

   Dim TempTime As String
   TempTime = Left$(pTime, 2) & Mid(pTime, 4, 2) & Right$(pTime, 2)
   svInternalTime = TempTime

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "svInternalTime")
   Err.Raise gErrhandler.LastErrNo, "svInternalTime", gErrhandler.LastErrMsg
End Function

'------ Convert Date And Time >> 20031201081559 >> 01/12/2003 08:15:59
'------ Cannot Validate Date and Time
Public Function svUserDate(ByVal pDate As String) As String
On Error GoTo ErrHandle

   Dim TempDate As String
   If Len(pDate) = 8 Then
      TempDate = Mid(pDate, 7, 2) & "/" & Mid(pDate, 5, 2) & "/" & Left$(pDate, 4)
   ElseIf Len(pDate) = 14 Then
      TempDate = Mid(pDate, 7, 2) & "/" & Mid(pDate, 5, 2) & "/" & Left$(pDate, 4) & " " & Mid(pDate, 9, 2) & ":" & Mid(pDate, 11, 2) & ":" & Mid(pDate, 13, 2)
   End If
   svUserDate = TempDate

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "svUserDate")
   Err.Raise gErrhandler.LastErrNo, "svUserDate", gErrhandler.LastErrMsg
End Function

'------ Convert Time >> 081559 >> 08:15:59
'------ Cannot Validate and Time
Public Function svUserTime(ByVal pTime As String) As String
On Error GoTo ErrHandle

   Dim TempTime As String
   TempTime = Left$(pTime, 2) & ":" & Mid(pTime, 3, 2) & ":" & Right$(pTime, 2)
   svUserTime = TempTime

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "svUserTime")
   Err.Raise gErrhandler.LastErrNo, "svUserTime", gErrhandler.LastErrMsg
End Function

Private Function CEngDate(ByVal s As String, MonthEN() As String) As String
On Error GoTo ErrHandle

   Dim OutDAte As String
   Dim yy As Integer
   Dim sTime As String
   
   If Len(s) = 0 Then Exit Function
   yy = Left$(s, 4)
   
   OutDAte = Mid$(s, 9, 2) & " " & MonthEN(val(Mid$(s, 6, 2))) & " " & yy
   sTime = Trim$(Mid$(s, 11))
   
   If Len(sTime) Then
      OutDAte = OutDAte & " " & sTime
   End If
   CEngDate = OutDAte

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CEngDate")
   Err.Raise gErrhandler.LastErrNo, "CEngDate", gErrhandler.LastErrMsg
End Function

Private Function CThaiDate(ByVal s As String, MonthTH() As String) As String
On Error GoTo ErrHandler

   Dim OutDAte As String
   Dim yy As Integer
   Dim sTime As String
   
   If Len(s) = 0 Then Exit Function
   yy = Left$(s, 4)
   If Abs(yy - YEAR(Now)) < 271 Then yy = yy + 543
   OutDAte = val(Mid$(s, 9, 2)) & " " & MonthTH(Mid$(s, 6, 2)) & " " & yy
   sTime = Trim$(Mid$(s, 11))
   If Len(sTime) Then
      OutDAte = OutDAte & " " & sTime
   End If
   CThaiDate = OutDAte

   Exit Function

ErrHandler:
   CThaiDate = ""
   Call gErrhandler.LogError(MODULE_NAME, "CThaiDate")
End Function

'================================================================================
'Description : Convert UserDate to thai Date with short year
'================================================================================

Private Function CThaiDateShortYear(ByVal s As String, MonthTH() As String) As String
On Error GoTo ErrHandler

   Dim OutDAte As String
   Dim yy As Integer
   Dim sTime As String
   
   If Len(s) = 0 Then Exit Function
   yy = Left$(s, 4)
   If Abs(yy - YEAR(Now)) < 271 Then yy = yy + 543
   OutDAte = val(Mid$(s, 9, 2)) & " " & MonthTH(Mid$(s, 6, 2)) & " " & Mid$(yy, 3)
   sTime = Trim$(Mid$(s, 11))
   If Len(sTime) Then
      OutDAte = OutDAte & " " & sTime
   End If
   CThaiDateShortYear = OutDAte

   Exit Function

ErrHandler:
   CThaiDateShortYear = ""
   Call gErrhandler.LogError(MODULE_NAME, "CThaiDateShortYear")
End Function

Public Function EmsValidate_Date(ByVal pData As String, _
                                                                      ByVal pCaption As String, _
                                                                      Optional ByVal isRequire As Boolean = False, _
                                                                      Optional ByVal isCheckOverSysDate As Boolean = False, _
                                                                      Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   Dim lYear As Long, lMonth As Long, lDay As Long
   Dim gCurrentDate As String
   Dim Date1 As Date
   Dim Date2 As Date
   Dim sDate1 As String
   Dim sDate2 As String

   EmsValidate_Date = False

   If Not isRequire Then
      If Trim$(pData) = gConstMskDate Or Trim$(pData) = "" Then
         EmsValidate_Date = True
         GoTo BEFORE_EXIT
      End If
   Else
      If Trim$(pData) = gConstMskDate Or Trim$(pData) = "" Then
         If isShowMsg Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   pData = Trim$(pData)
   If InStr(pData, "_") <> 0 Then
      If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   lYear = val(Right$(pData, 4))
   lMonth = val(Mid(pData, 4, 2))
   lDay = val(Left$(pData, 2))
   
   If val(lYear) < val(gConstYearLimit) Then
      If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ. ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(lYear) > val(gConstYearMax) Then
      If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY พ.ศ. ไม่มากกว่า " & gConstYearMax & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(lMonth) < 1 Or val(lMonth) > 12 Then
      If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY เดือน ต้องอยู่ระหว่าง 1 - 12]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Select Case val(lMonth)
         Case 1, 3, 5, 7, 8, 10, 12    'เดือนที่มี 31 วัน
            If val(lDay) < 1 Or val(lDay) > 31 Then
               If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 31]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         Case 4, 6, 9, 11                   'เดือนที่มี 30 วัน
            If val(lDay) < 1 Or val(lDay) > 30 Then
               If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 30]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         Case 2                                  'เดือนกุมภาพันธ์
            If val(lYear) Mod 4 = 3 Then
               If val(lDay) < 1 Or val(lDay) > 29 Then
                  If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 29]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            Else
               If val(lDay) < 1 Or val(lDay) > 28 Then
                  If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วัน ต้องอยู่ระหว่าง 1 - 28]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            End If
      End Select
   End If
   
   If isCheckOverSysDate Then
      'วันที่ปัจจุบัน (พ.ศ.)
      gCurrentDate = (Left$(gCurrentDateTime, 10))
      
      sDate1 = DateDMY2YMD(pData)
      sDate2 = gCurrentDate
      
      Date1 = DateSerial(Left$(sDate1, 4), Mid$(sDate1, 6, 2), Mid$(sDate1, 9, 2))
      Date2 = DateSerial(Left$(sDate2, 4), Mid$(sDate2, 6, 2), Mid$(sDate2, 9, 2))
      
      If DateDiff("d", Date1, Date2) < 0 Then
         If isShowMsg Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "[DD/MM/YYYY วันที่ต้องไม่มากกว่าวันที่ปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   EmsValidate_Date = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_Date")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function EmsValidate_Date_FromTo(ByVal pDataFrom As String, _
                                                                                    ByVal pDataTo As String, _
                                                                                    ByVal pCaptionFrom As String, _
                                                                                    ByVal pCaptionTo As String, _
                                                                                    Optional ByVal isRequireFrom As Boolean = False, _
                                                                                    Optional ByVal isRequireTo As Boolean = False, _
                                                                                    Optional ByVal isCheckOverSysDate As Boolean = False, _
                                                                                    Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle
   
   EmsValidate_Date_FromTo = False
      
   If Not isRequireTo Then
      If pDataTo = gConstMskDate Then
         If Not EmsValidate_Date(pDataFrom, pCaptionFrom, isRequireFrom, isCheckOverSysDate) Then
            pErrType = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
            
         EmsValidate_Date_FromTo = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   
   If Not EmsValidate_Date(pDataFrom, pCaptionFrom, True, isCheckOverSysDate) Then
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
      
   If Not EmsValidate_Date(pDataTo, pCaptionTo, True, isCheckOverSysDate) Then
      pErrType = Enum_ErrorType.ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If

   If DateCompare(pDataFrom, pDataTo) < 0 Then
      MsgBox "ข้อมูล" & pCaptionFrom & " มากกว่า " & pCaptionTo & "โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   EmsValidate_Date_FromTo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_Date_FromTo")
   Err.Raise gErrhandler.LastErrNo, "EmsValidate_Date_FromTo", gErrhandler.LastErrMsg
End Function

Public Function EmsValidate_Date_FromTo_Ex(mskDateFrom As MaskEdBox, _
                                                                                             mskDateTo As MaskEdBox, _
                                                                                             ByVal pCaptionFrom As String, _
                                                                                             ByVal pCaptionTo As String, _
                                                                                             Optional ByVal isRequireFrom As Boolean = False, _
                                                                                             Optional ByVal isRequireTo As Boolean = False, _
                                                                                             Optional ByVal isCheckOverSysDate As Boolean = False, _
                                                                                             Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle
   
   EmsValidate_Date_FromTo_Ex = False
      
   If Not EmsValidate_Date_FromTo(mskDateFrom.Text, mskDateTo.Text, pCaptionFrom, pCaptionTo, isRequireFrom, isRequireTo, isCheckOverSysDate, pErrType) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDateTo.Text = gConstMskDate Then
      If mskDateFrom.Text <> gConstMskDate Then
         mskDateTo.Text = mskDateFrom.Text
      End If
   End If
   
   EmsValidate_Date_FromTo_Ex = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_Date_FromTo_Ex")
   Err.Raise gErrhandler.LastErrNo, "EmsValidate_Date_FromTo_Ex", gErrhandler.LastErrMsg
End Function
