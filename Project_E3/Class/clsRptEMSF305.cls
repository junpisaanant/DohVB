VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF305"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF305"
Private Const REPORT_NAME As String = "ใบสั่งจ่ายน้ำมัน"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray

Private mTotalPrice As Double

Private mCol() As Long
Private mP_SERVICE_TYPE_DESC As String

Private mLastYofPage As Double
Private mStartYofHeader As Double 'Y position begin of header
Private mStartYofHeader2 As Double 'Y position begin of header
Private mblPrintLeftLine As Boolean
Private mLastY As Double

Private mBudgetEquipTypeDesc As String

'/* variable for service E3_GetPetrolRequest return */

Private mPETROL_REQUEST_ID As String
Private mPETROL_CONTROL_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mP_YEAR_MONTH As String
Private mP_SERVICE_TYPE As String
Private mP_DOH_NO_CAR As String
Private mP_DOC_STATUS As String
Private mDOC_DATE As String
Private mBUDGET_YEAR As String
Private mFROM_ORG As String
Private mTO_USER As String
Private mDOH_ID As String
Private mDOH_NO As String
Private mFLAG_FOR_JOB As String
Private mSERVICE_TABLE_ID As String
Private mP608 As String
Private mREPAIR_ORDER_ID As String
Private mP601 As String
Private mRequest_Name As String
Private mRequest_Position As String
Private mAPPROVE_REQ_NAME As String
Private mAPPROVE_REQ_POSITION As String
Private mAPPROVE_REQ_DATE As String
Private mAPPROVE_PAY_NAME As String
Private mAPPROVE_PAY_DATE As String
Private mPAY_NAME As String
Private mPay_Date As String
Private mACCOUNT_NAME As String
Private mACCOUNT_DATE As String
Private mRECEIVE_NAME As String
Private mRECEIVE_POSITION As String
Private mRECEIVE_DATE As String
Private mDOC_STATUS As String
Private mNOTCLOSE_RR_DOC_NO As String
Private mLastMeter As String
Private mCurrentMeter As String

Private Const CONST_N_COLCOUNT = 10
Private Const CONST_N_PETROL_REQ_D_ID = 0
Private Const CONST_N_PETROL_GRADE_ID = 1
Private Const CONST_N_PETROL_GRADE_CODE = 2
Private Const CONST_N_PETROL_GRADE_DESC = 3
Private Const CONST_N_UNIT_SHORT_NAME = 4
Private Const CONST_N_PETROL_QUANTITY = 5
Private Const CONST_N_REQUEST_DESC = 6
Private Const CONST_N_PREVIOUS_QUANTITY = 7
Private Const CONST_N_PREVIOUS_DATE = 8
Private Const CONST_N_PRICE = 9



Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CGrdArray
   mCArrReportN.init (CONST_N_COLCOUNT)
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportN = Nothing
   Exit Sub
   
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
End Property

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mParam.Add(Item, Key)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function

Private Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Operate(True, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle

   
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pDataN() As String
   
   

   GetData = False
   
   strServiceName = "E3_GetPetrolRequest"
   
   mCArrReportN.Clear
   
         
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "เลขที่ใบสั่งจ่ายน้ำมัน") Then GoTo BEFORE_EXIT
   
 
   mPETROL_REQUEST_ID = SASDGetValue(gSASc, lngSout, "PETROL_REQUEST_ID")
   mPETROL_CONTROL_ID = SASDGetValue(gSASc, lngSout, "PETROL_CONTROL_ID")
   
   mORG_CODE_SCODE = Format_OrgAddress(SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE"))
   mOrg_Name = SASDGetValue(gSASc, lngSout, "ORG_NAME")

   mP_YEAR_MONTH = SASDGetValue(gSASc, lngSout, "P_YEAR_MONTH")
   
   
   mP_SERVICE_TYPE = SASDGetValue(gSASc, lngSout, "P_SERVICE_TYPE")
   mP_DOH_NO_CAR = Format_Machine(SASDGetValue(gSASc, lngSout, "P_DOH_NO_CAR"), True)
   mP_SERVICE_TYPE_DESC = GetServiceTypeDesc2(mP_SERVICE_TYPE)
   mP_DOC_STATUS = SASDGetValue(gSASc, lngSout, "P_DOC_STATUS")
   mDOC_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   

   mFROM_ORG = SASDGetValue(gSASc, lngSout, "FROM_ORG")
   mTO_USER = SASDGetValue(gSASc, lngSout, "TO_USER")
   mDOH_NO = Format_Machine(SASDGetValue(gSASc, lngSout, "DOH_NO"), True)
   mDOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   
   mFLAG_FOR_JOB = SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB")
   mSERVICE_TABLE_ID = SASDGetValue(gSASc, lngSout, "SERVICE_TABLE_ID")
   mREPAIR_ORDER_ID = SASDGetValue(gSASc, lngSout, "REPAIR_ORDER_ID")
   mP608 = SASDGetValue(gSASc, lngSout, "P608")
   mP601 = SASDGetValue(gSASc, lngSout, "P601")
   
   mLastMeter = SASDGetValue(gSASc, lngSout, "LAST_METER")
   mCurrentMeter = SASDGetValue(gSASc, lngSout, "CURRENT_METER")

   mRequest_Name = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
   mRequest_Position = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
   
   mAPPROVE_REQ_NAME = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_NAME")
   mAPPROVE_REQ_POSITION = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_POSITION")
   mAPPROVE_REQ_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "APPROVE_REQ_DATE"))
   
   mAPPROVE_PAY_NAME = SASDGetValue(gSASc, lngSout, "APPROVE_PAY_NAME")
   mAPPROVE_PAY_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "APPROVE_PAY_DATE"))
   
   mPAY_NAME = SASDGetValue(gSASc, lngSout, "PAY_NAME")
   mPay_Date = UserDateToThai(SASDGetValue(gSASc, lngSout, "PAY_DATE"))
   
   mACCOUNT_NAME = SASDGetValue(gSASc, lngSout, "ACCOUNT_NAME")
   mACCOUNT_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "ACCOUNT_DATE"))
   
 
   mRECEIVE_NAME = SASDGetValue(gSASc, lngSout, "RECEIVE_NAME")
   mRECEIVE_POSITION = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   mRECEIVE_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "RECEIVE_DATE"))
   
   mDOC_STATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   mNOTCLOSE_RR_DOC_NO = SASDGetValue(gSASc, lngSout, "NOTCLOSE_RR_DOC_NO")
   
   

   ReDim pDataN(CONST_N_COLCOUNT) As String
   lngRecordCount = val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT"))
   For i = 1 To lngRecordCount
      
      lngRow = i - 1

      pDataN(CONST_N_PETROL_REQ_D_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_REQ_D_ID", lngRow)
      pDataN(CONST_N_PETROL_GRADE_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_ID", lngRow)
      pDataN(CONST_N_PETROL_GRADE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_CODE", lngRow)
      pDataN(CONST_N_PETROL_GRADE_DESC) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_DESC", lngRow)
      pDataN(CONST_N_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME", lngRow)
      pDataN(CONST_N_PETROL_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "PETROL_QUANTITY", lngRow))
      pDataN(CONST_N_REQUEST_DESC) = SASDGetValue_Array(gSASc, lngSout, "REQUEST_DESC", lngRow)
      pDataN(CONST_N_PREVIOUS_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "PREVIOUS_QUANTITY", lngRow))
      pDataN(CONST_N_PREVIOUS_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "PREVIOUS_DATE", lngRow))
      pDataN(CONST_N_PRICE) = SASDGetValue_Array(gSASc, lngSout, "PRICE", lngRow)
      
      mTotalPrice = mTotalPrice + val(Format(pDataN(CONST_N_PRICE), "###0.00"))
      
      pDataN(CONST_N_PRICE) = Format_Number(pDataN(CONST_N_PRICE))
      
      If Not mCArrReportN.Add(pDataN) Then GoTo BEFORE_EXIT
   Next i
      
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim strprint As String
   Dim strFormat As String
   Dim i As Long
   Dim pPenStyle As PenStyleSettings
   Dim startYofApproveName As Double

   Operate = False
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   
   
With mVSP
   .PaperSize = pprA4
   .Orientation = orPortrait
   .PaperSize = pprA4
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP

   .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   pPenStyle = .penStyle

   .StartDoc (True)
   
    
   '           "20  |10  |26       |14  |30;"
   'strFormat = "<!20|^!10|>!13|^!13|>!14|<!30;"
   strFormat = "<!20|>!11|^!11|>!14|^!11|>!13|<!20" & VSP_NEW_LINE
   
   mblPrintLeftLine = True

   For i = 1 To mCArrReportN.ItemCount
      strprint = mCArrReportN(i, CONST_N_PETROL_GRADE_DESC) & "|" & _
               Format_PetrolQuantity(mCArrReportN(i, CONST_N_PREVIOUS_QUANTITY)) & "|" & _
               mCArrReportN(i, CONST_N_PREVIOUS_DATE) & "|" & _
               Format_PetrolQuantity(mCArrReportN(i, CONST_N_PETROL_QUANTITY)) & "|" & _
               mCArrReportN(i, CONST_N_UNIT_SHORT_NAME) & "|" & _
               mCArrReportN(i, CONST_N_PRICE) & "|" & _
               mCArrReportN(i, CONST_N_REQUEST_DESC) & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      mLastYofPage = .currentY
   Next i
   
   
   
   '/* Start Fix position '*/

'   Height of remark from  /* to */  ~ 3200 twips
   If .currentY + 5300 > .PageHeight - .MarginBottom Then 'Check have space for print signature
       Call .NewPage
   End If
   .currentY = .PageHeight - .MarginBottom - 5300
    
   
   
   mblPrintLeftLine = False
   
   '/* draw line column of data last page
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 8, mStartYofHeader, .currentY)
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data
   
   
   
   strFormat = "^20|>11|^11|>!14|^!11|>!13|<20" & VSP_NEW_LINE
   strprint = "||||รวม|" & Format(mTotalPrice, "#,##0.00") & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
'   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 5, 6)
   
   .FreeLine
   
   strFormat = "<15|^30|^5|<15|^30|^5" & VSP_NEW_LINE
   strprint = "เลขไมล์ครั้งก่อน|" & mLastMeter & "|กม.|เลขไมล์ปัจจุบัน|" & mCurrentMeter & "|กม." & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .FreeLine
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of fix
   
   startYofApproveName = .currentY
   
   strFormat = "<13|^!30|<14|^!43" & VSP_NEW_LINE
   strprint = "ผู้เบิก||" & "จ่ายเมื่อ|" & mPay_Date & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   If Len(mRequest_Name) <> 0 Then
      strFormat = ">10|^31|<!2|<2|<12|^!43" & VSP_NEW_LINE
      strprint = "|( " & mRequest_Name & " )||" & "|คลังพัสดุ|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Else
      strFormat = ">10|^31|<!2|<2|<12|^!43" & VSP_NEW_LINE
      strprint = "(||)|" & "|คลังพัสดุ|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   
   If Len(mPAY_NAME) <> 0 Then
      strFormat = ">10|^31|<!2|<2|>12|^40|<!3" & VSP_NEW_LINE
      strprint = "ตำแหน่ง|" & mRequest_Position & "||" & "||( " & mPAY_NAME & " )|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Else
      strFormat = ">10|^31|<!2|<2|>12|^40|<!3" & VSP_NEW_LINE
      strprint = "ตำแหน่ง|" & mRequest_Position & "||" & "|(||)" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   
   .penStyle = psDot
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'Split line of signature section
   .penStyle = pPenStyle
   
   strFormat = "<13|^!30|<14|^!43" & VSP_NEW_LINE
   strprint = "ผู้อนุมัติให้เบิก||ลงบัญชีพัสดุเมื่อ|" & mACCOUNT_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   If Len(mAPPROVE_REQ_NAME) <> 0 Then
      strFormat = ">10|^31|<!2|<2|<12|^!43" & VSP_NEW_LINE
      strprint = "|( " & mAPPROVE_REQ_NAME & " )|||บัญชีพัสดุ|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Else
      strFormat = ">10|^31|<!2|<2|<12|^!43" & VSP_NEW_LINE
      strprint = "(||)||บัญชีพัสดุ|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   
   If Len(mACCOUNT_NAME) <> 0 Then
      strFormat = ">10|^31|<!2|<2|>12|^40|<!3" & VSP_NEW_LINE
      strprint = "ตำแหน่ง|" & mAPPROVE_REQ_POSITION & "||||( " & mACCOUNT_NAME & " )|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Else
      strFormat = ">10|^31|<!2|<2|>12|^40|<!3" & VSP_NEW_LINE
      strprint = "ตำแหน่ง|" & mAPPROVE_REQ_POSITION & "|||(||)" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   
   
   strFormat = ">10|^31|<!2|<2|<12|^!43" & VSP_NEW_LINE
   strprint = "|" & IIf(Len(mAPPROVE_REQ_DATE) > 0, mAPPROVE_REQ_DATE, "...../...../.....") & "||" & "|||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .penStyle = psDot
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'Split line of signature section
   .penStyle = pPenStyle
   
   strFormat = "<13|^!30|<14|^!43" & VSP_NEW_LINE
   strprint = "จ่ายได้|" & "|" & "รับของเมื่อ|" & mRECEIVE_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   strFormat = ">10|^31|^!2|<2|<12|^!43" & VSP_NEW_LINE
   strprint = "หัวหน้าพัสดุ|||" & "|ผู้รับของ|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   If Len(mAPPROVE_PAY_NAME) <> 0 And Len(mRECEIVE_NAME) <> 0 Then
      strFormat = ">10|^31|<!2|<2|>12|^40|<!3" & VSP_NEW_LINE
      strprint = "|( " & mAPPROVE_PAY_NAME & " )||||( " & mRECEIVE_NAME & " )|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   ElseIf Len(mAPPROVE_PAY_NAME) <> 0 And Len(mRECEIVE_NAME) = 0 Then
      strFormat = ">10|^31|<!2|<2|>12|^40|<!3" & VSP_NEW_LINE
      strprint = "|( " & mAPPROVE_PAY_NAME & " )|||(||)" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   ElseIf Len(mAPPROVE_PAY_NAME) = 0 And Len(mRECEIVE_NAME) <> 0 Then
      strFormat = ">10|^31|<!2|<2|>12|^40|<!3" & VSP_NEW_LINE
      strprint = "(||)|||( " & mRECEIVE_NAME & " )|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Else
      strFormat = ">10|^31|<!2|<2|>12|^40|<!3" & VSP_NEW_LINE
      strprint = "(||)||(||)" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   
   strFormat = ">10|^31|^!2|<2|<12|^!43" & VSP_NEW_LINE
   strprint = "|" & IIf(Len(mAPPROVE_PAY_DATE) > 0, mAPPROVE_PAY_DATE, "...../...../.....") & "||" & "|ตำแหน่ง|" & mRECEIVE_POSITION & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'Bottom line of signature section
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, startYofApproveName, .currentY) 'Left line of last page
   
   
   .EndDoc
End With
   
   
   Operate = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strprint As String
Dim strFormat As String


   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
   
With mVSP
   .FontName = G_FONTNAMEHEADER
   .FontSize = G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   mStartYofHeader = .currentY
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header
   
   strFormat = "^!20|^!22|^!14|^!11|^!13|^!20" & VSP_NEW_LINE
   strprint = "รายการ|เบิกครั้งสุดท้าย|จำนวนเบิกครั้งนี้|หน่วย|ราคา|ใช้งาน" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2)
   
   mStartYofHeader2 = .currentY
   
   '           "20  |10  |26       |14  |30;"
   strFormat = "^!20|^!11|^!11|^!14|^!11|^!13|^!20" & VSP_NEW_LINE
   strprint = "|จำนวน|วันที่||||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of header
   
End With
   
   
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim strFormat As String

'/* Print Left Line of Auto new page
With mVSP
   If mblPrintLeftLine = True Then
      Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 1, mStartYofHeader, mLastYofPage)
   End If
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strprint As String
Dim strFormat As String
Dim LastY As Double

   If Not mblnNewPage Then GoTo BEFORE_EXIT
With mVSP
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   
   LastY = .currentY
   
   strFormat = "18|^64|<18" & VSP_NEW_LINE
   strprint = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = LastY
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   
   strFormat = "18|^64|<18" & VSP_NEW_LINE
   strprint = mBudgetEquipTypeDesc & "||พ. 1-03" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "<82|<18" & VSP_NEW_LINE
   strprint = "หน่วยงาน" & space$(1) & mORG_CODE_SCODE & space$(2) & mOrg_Name & "|กรมทางหลวง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "|เริ่มใช้ 1 ก.ย. 16" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "<60|<40" & VSP_NEW_LINE
   strprint = "จาก" & space$(3) & mFROM_ORG & "|เลขที่" & space$(3) & mParam("DOC_NO") & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "ถึง" & space$(3) & mTO_USER & "|วันที่" & space$(3) & mDOC_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   If mP_SERVICE_TYPE = SEVICE_TYPE_CAR_FLAG Then
      strprint = "|หน่วยงาน" & space$(3) & mP_SERVICE_TYPE_DESC & space$(2) & mP_DOH_NO_CAR & VSP_NEW_LINE
   Else
      strprint = "|หน่วยงาน" & space$(3) & mP_SERVICE_TYPE_DESC & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "ขอเบิกใช้กับยานพาหนะ/เครื่องจักรหมายเลขกรม" & space$(3) & mDOH_NO & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   Call .AddTable(strFormat, "", "|" & VSP_NEW_LINE, mCol) ' line feed
   
   
   PrintHeader
   
   
   
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub


 
 
