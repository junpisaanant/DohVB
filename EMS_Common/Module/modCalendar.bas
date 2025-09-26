Attribute VB_Name = "modCalendar"
Option Explicit
Private Const MODULE_NAME = "modCalendar"
Public gReturnDate As String

Public Function Date2Str(ByVal pDate As Date, Optional ByVal isThai As Boolean = False _
                                       , Optional ByVal dayDelimeter1 As String = "/" _
                                       , Optional ByVal TimeDelimeter1 As String = ":") As String
On Error GoTo ErrHandle
Dim iyear As Integer
Dim s As String
Dim DayDelimeter2 As String
   DayDelimeter2 = "-"
   iyear = IIf(isThai, 543, 0)
      s = Format(VBA.year(pDate), "0000") & dayDelimeter1 & Format(VBA.month(pDate), "00") & dayDelimeter1 & Format(VBA.day(pDate), "00")
      s = s & " " & Format(Hour(pDate), "00") & TimeDelimeter1 & Format(Minute(pDate), "00") & TimeDelimeter1 & Format(Second(pDate), "00")
   Date2Str = s
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Date2Str")
   Err.Raise gErrhandler.LastErrNo, "Date2Str", gErrhandler.LastErrMsg
End Function

Public Function GetCalendarDate(pOldDate As String) As String
On Error GoTo ErrHandle
   Dim pTemp As String
   pTemp = pOldDate
   gReturnDate = ""
   If Len(Trim$(pTemp)) <> 0 Then
      pTemp = mID$(InternalDate(pTemp), 1, 10)
      'pTemp = Mid$(CThaiShortDate_InternalDate(pTemp, True), 1, 10)
      frmCalendar.Calendar1.year = mID$(pTemp, 1, 4)
      frmCalendar.Calendar1.month = mID$(pTemp, 6, 2)
      frmCalendar.Calendar1.day = mID$(pTemp, 9, 2)
   End If
   frmCalendar.show vbModal
   If gReturnDate = "CR" Then
      GetCalendarDate = "__/__/____"
   ElseIf gReturnDate <> "" Then
      GetCalendarDate = mID$(UserDate(gReturnDate), 1, Len(UserDate(gReturnDate)) - 9)
   Else
      GetCalendarDate = pOldDate
   End If
   Unload frmCalendar
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCalendarDate")
   Err.Raise gErrhandler.LastErrNo, "GetCalendarDate", gErrhandler.LastErrMsg
End Function

Public Sub ClickCalendar(pmskdate As MaskEdBox)
On Error GoTo ErrHandle
   Dim oldDate As String
   Dim newDate As String
   Dim lYear As Long

   oldDate = pmskdate.Text
   If InStr(1, oldDate, "_") > 0 Then
      oldDate = ""
   Else
      If Not Validate_Date(oldDate, True, , , False) Then
         oldDate = ""
      Else
         lYear = val(Right$(oldDate, 4))
         If lYear < val(gConstYearLimit) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ปี พ.ศ.", " [ พ.ศ. ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         oldDate = BC2EngDate(oldDate) 'Convert to Eng date
      End If
   End If
   newDate = GetCalendarDate(oldDate)
   If newDate = "" Or InStr(1, newDate, "_") > 0 Then
      newDate = "__/__/____"
   Else
      newDate = BCDate(newDate)  'Convert to Thai date
   End If
   pmskdate.Text = newDate
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClickCalendar")
   Err.Raise gErrhandler.LastErrNo, "ClickCalendar", gErrhandler.LastErrMsg
End Sub
