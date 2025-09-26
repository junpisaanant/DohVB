Attribute VB_Name = "modDate_acc"
Option Explicit

Private Const MODULE_NAME = "modDate"
Private mLock As ClsLockUI

Public Function Validate_Date_FromTo(pUserDateFrom As String, pUserDateTo As String, pStr1 As String, pStr2 As String, Optional ChkOverSYSDATE As Boolean = False) As Boolean
On Error GoTo ErrHandle

   Validate_Date_FromTo = False
      
      If pUserDateTo <> gConstMskDate Then
         If Not Validate_Date(pUserDateTo, True, , pStr2, True, ChkOverSYSDATE) Then GoTo BEFORE_EXIT

         If Not Validate_Date(pUserDateFrom, True, , pStr1, , ChkOverSYSDATE) Then GoTo BEFORE_EXIT
         
         If DateCompare(pUserDateFrom, pUserDateTo) < 0 Then
            Call GetResMsg(0, "ข้อมูล" & pStr1 & "มากกว่า" & pStr2 & "โปรดระบุใหม่" _
                     , , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   
   Validate_Date_FromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date_FromTo")
   err.Raise gErrhandler.LastErrNo, "Validate_Date_FromTo", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Date(ByVal pData As String, _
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

   AccValidate_Date = False

   If Not isRequire Then
      If Trim$(pData) = gConstMskDate Or Trim$(pData) = "" Then
         AccValidate_Date = True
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

   AccValidate_Date = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Date")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function AccValidate_Date_FromTo(ByVal pDataFrom As String, _
                                                                                    ByVal pDataTo As String, _
                                                                                    ByVal pCaptionFrom As String, _
                                                                                    ByVal pCaptionTo As String, _
                                                                                    Optional ByVal isRequireFrom As Boolean = False, _
                                                                                    Optional ByVal isRequireTo As Boolean = False, _
                                                                                    Optional ByVal isCheckOverSysDate As Boolean = False, _
                                                                                    Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Date_FromTo = False
      
   If Not isRequireTo Then
      If pDataTo = gConstMskDate Then
         If Not AccValidate_Date(pDataFrom, pCaptionFrom, isRequireFrom, isCheckOverSysDate) Then
            pErrType = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
            
         AccValidate_Date_FromTo = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date(pDataFrom, pCaptionFrom, True, isCheckOverSysDate) Then
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Date(pDataTo, pCaptionTo, True, isCheckOverSysDate) Then
      pErrType = Enum_ErrorType.ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If

   If DateCompare(pDataFrom, pDataTo) < 0 Then
      MsgBox "ข้อมูล" & pCaptionFrom & " มากกว่า " & pCaptionTo & "โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   AccValidate_Date_FromTo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Date_FromTo")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Date_FromTo", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Date_FromTo_Ex(mskDateFrom As MaskEdBox, _
                                                                                             mskDateTo As MaskEdBox, _
                                                                                             ByVal pCaptionFrom As String, _
                                                                                             ByVal pCaptionTo As String, _
                                                                                             Optional ByVal isRequireFrom As Boolean = False, _
                                                                                             Optional ByVal isRequireTo As Boolean = False, _
                                                                                             Optional ByVal isCheckOverSysDate As Boolean = False, _
                                                                                             Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Date_FromTo_Ex = False
      
   If Not AccValidate_Date_FromTo(mskDateFrom.Text, mskDateTo.Text, pCaptionFrom, pCaptionTo, isRequireFrom, isRequireTo, isCheckOverSysDate, pErrType) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDateTo.Text = gConstMskDate Then
      If mskDateFrom.Text <> gConstMskDate Then
         mskDateTo.Text = mskDateFrom.Text
      End If
   End If
   
   AccValidate_Date_FromTo_Ex = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Date_FromTo")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Date_FromTo", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Date_Compare(ByVal pDataFrom As String, _
                                                                                       ByVal pDataTo As String, _
                                                                                       ByVal pCaptionFrom As String, _
                                                                                       ByVal pCaptionTo As String, _
                                                                                       ByVal pOperator As Enum_DateCompare, _
                                                                                       Optional ByVal pMsgEx As String) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Date_Compare = False
   
   Select Case pOperator
      Case DATECMP_GREATER
         If DateCompare(pDataTo, pDataFrom) > 0 Then
            MsgBox GetMsg(Invalid_Data, pCaptionFrom, " " & pCaptionFrom & "ต้องไม่มากกว่า" & pCaptionTo & pMsgEx), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
      Case DATECMP_LESSER
         If DateCompare(pDataTo, pDataFrom) < 0 Then
            MsgBox GetMsg(Invalid_Data, pCaptionFrom, " " & pCaptionFrom & "ต้องไม่น้อยกว่า" & pCaptionTo & pMsgEx), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
      Case DATECMP_EQUAL
         If DateCompare(pDataTo, pDataFrom) = 0 Then
            MsgBox GetMsg(Invalid_Data, pCaptionFrom, " " & pCaptionFrom & "ต้องไม่เท่ากับ" & pCaptionTo & pMsgEx), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
      Case DATECMP_EQUAL_GREATER
         If DateCompare(pDataTo, pDataFrom) >= 0 Then
            MsgBox GetMsg(Invalid_Data, pCaptionFrom, " " & pCaptionFrom & "ต้องไม่มากกว่าหรือเท่ากับ" & pCaptionTo & pMsgEx), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
      Case DATECMP_EQUAL_LESSER
         If DateCompare(pDataTo, pDataFrom) <= 0 Then
            MsgBox GetMsg(Invalid_Data, pCaptionFrom, " " & pCaptionFrom & "ต้องไม่น้อยกว่าหรือเท่ากับ" & pCaptionTo & pMsgEx), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
      Case DATECMP_NOT_EQUAL
         If DateCompare(pDataTo, pDataFrom) <> 0 Then
            MsgBox GetMsg(Invalid_Data, pCaptionFrom, " " & pCaptionFrom & "ต้องเท่ากับ" & pCaptionTo & pMsgEx), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   AccValidate_Date_Compare = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Date_Compare")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Date_Compare", gErrhandler.LastErrMsg
End Function

Private Function CBThaiDate(ByVal s As String, MonthTH() As String) As String
   On Error GoTo ErrHandler
   Dim OutDAte As String
   Dim yy As Integer
   Dim sTime As String
   
   If Len(s) = 0 Then Exit Function
   yy = Left$(s, 4)
   If Abs(yy - year(Now)) < 271 Then yy = yy + 543
   OutDAte = val(Mid$(s, 9, 2)) & " " & MonthTH(Mid$(s, 6, 2)) & " " & Mid(CStr(yy), 3, 2)
   sTime = Trim$(Mid$(s, 11))
   If Len(sTime) Then
      OutDAte = OutDAte & " " & sTime
   End If
   CBThaiDate = OutDAte

   Exit Function

ErrHandler:
   CBThaiDate = ""
   Call gErrhandler.LogError(MODULE_NAME, "CBThaiDate")
End Function

Public Function ThaiShortDate2(ByVal s As String) As String
On Error GoTo ErrHandle
   ThaiShortDate2 = CBThaiDate(s, ShortMonthTH)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ThaiShortDate2")
End Function

Public Function AccValidate_Date_InBudgetYear(ByVal pDate As String, ByVal pBudgetYear As String, pCaption As String, Optional ByVal isRequire As Boolean = False) As Boolean
   On Error GoTo ErrHandle
   Dim lBudgetYear As Long
   Dim lYear As Long
   Dim lMonth As Long
   Dim lDay As Long
   AccValidate_Date_InBudgetYear = False
   
   If Not AccValidate_Date(pDate, pCaption, isRequire, False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not isRequire And pDate = gConstMskDate Then
      AccValidate_Date_InBudgetYear = True
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(pBudgetYear) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(pBudgetYear) Or Len(pBudgetYear) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   lBudgetYear = val(pBudgetYear)
   lYear = val(Right$(pDate, 4))
   lMonth = val(Mid(pDate, 4, 2))
   lDay = val(Left$(pDate, 2))
   
   If lMonth >= 10 Then
      lYear = lYear + 1
   End If
   
   If lBudgetYear <> lYear Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "", vbNewLine & "วันที่ " & pDate & " ไม่ใช่วันที่ ในปีงบประมาณ " & lBudgetYear), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   AccValidate_Date_InBudgetYear = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date_InBudgetYear")
   err.Raise gErrhandler.LastErrNo, "Validate_Date_InBudgetYear", gErrhandler.LastErrMsg
End Function

