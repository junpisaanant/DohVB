VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR315"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR315"
Private Const REPORT_NAME As String = "รูปแบบบริการหล่อลื่น"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private mblPrintHeaderP As Boolean
Private mblPrintHeaderM As Boolean

Private mLastYofP As Double 'lastY postion of array P
Private mLastYofM As Double 'lastY postion of array M

Private mStartYofHeaderP As Double
Private mStartYofHeaderM As Double

Private mblPrintHeadToolN As Boolean 'flag for check print Head of ArrayN type "T"





'/* Variable for service E3_RepEMSR315 return */
Private Const C_COL_COUNT_HEAD = 7
Private Type Head_OutputType
   SP_DESC As String
   MODEL_CODE As String
   MODEL_NAME As String
   LUBRICATE_CYCLE As String
   FUEL_CONSUMTION As String
   REMARK As String
   Status As String
End Type

Private Const C_COL_COUNT_N = 3
Private Type N_OutputType
   DETAIL_TYPE As String
   SERVICE_CODE As String
   SERVICE_DESC As String
End Type

Private Const C_COL_COUNT_P = 8
Private Type P_OutputType
   DETAIL_TYPE As String
   SERVICE_CODE As String
   make_code As String
   PART_CODE As String
   PART_NAME As String
   amount As String
   UNIT_SHORT_NAME As String
   PART_TYPE_CODE As String
End Type

Private Const C_COL_COUNT_M = 4
Private Type M_OutputType
   EQ_MAKE_CODE As String
   EQ_MAKE_NAME As String
   EQ_MODEL_CODE As String
   EQ_MODEL_NAME As String
End Type

Private mReportH As Head_OutputType
Private mReportN As N_OutputType
Private mReportM As M_OutputType
Private mReportP As P_OutputType

Private mCol() As Long

Private Const CONST_FORMAT_LIST_TYPE = "<99|1" & VSP_NEW_LINE
Private Const CONST_FORMAT_N = "             2|<10|<88" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_P = "       ^9|^10|^12|^17|^20|^8|^12|^12" & VSP_NEW_LINE '8 cols
Private Const CONST_FORMAT_TABLE_DETAIL_P = "^9|<10|^12|<17|<20|>8|<12|^12" & VSP_NEW_LINE '8 cols
Private Const CONST_FORMAT_TABLE_M = "       ^12|^38|^10|^40" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL_M = "^12|<38|^10|<40" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<30|^40|>30" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT1 = "<20|<40|<40" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<60|<40" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT3 = "<99|1" & VSP_NEW_LINE

Private Const DETAIL_TYPE_EQUIPMENT = "เครื่องจักร"
Private Const DETAIL_TYPE_TOOL = "อุปกรณ์ติดรถ"
Private Const DETAIL_TYPE_EQUIPMENT_FLAG = "E"
Private Const DETAIL_TYPE_TOOL_FLAG = "T"

Private mPreviousServiceCodeN As String
Private mPreviousDetailTypeN As String

Private mPreviousServiceCodeP As String



Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   
   mblnNewPage = True
   mblnPrintHeader = True
   

   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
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
   Previews = Preview_Report(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Preview_Report(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

Private Function Preview_Report(errcode As Long) As Boolean
On Error GoTo ErrHandle


   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pDataH As Head_OutputType
   Dim pDataN As N_OutputType
   Dim pDataM As M_OutputType
   Dim pDataP As P_OutputType
   
   Dim row As Long
   
   Dim in_model_code As String
   
   'Header
   Dim out_sp_desc As String
   Dim out_model_code As String
   Dim out_model_name As String
   Dim out_LUBRICATE_CYCLE As String
   Dim out_fuel_consumtion As String
   Dim out_remark As String
   Dim out_status As String
   
   'Array N
   Dim out_detail_type_n As String
   Dim out_service_code_n As String
   Dim out_service_desc_n As String
   
   'Array P
   Dim out_detail_type_p As String
   Dim out_service_code_p As String
   Dim out_make_code_p As String
   Dim out_part_code_p As String
   Dim out_part_name_p As String
   Dim out_amount_p As String
   Dim out_unit_short_name_p As String
   Dim out_part_type_code_p As String
   
   'Array M
   Dim out_eq_make_code_m As String
   Dim out_eq_make_name_m As String
   Dim out_eq_model_code_m As String
   Dim out_eq_model_name_m As String
   
   Dim RowCount As Long
   Dim blnEOF As Boolean
   Dim i As Long
   Dim lngTemp() As Long
   
   
   Preview_Report = False
   
   in_model_code = mParam("MODEL_CODE")
   
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "MODEL_CODE", in_model_code) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E3_RepEMSR315", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If (rcode <= 0) Then
      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError)
      GoTo BEFORE_EXIT
   End If
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If Val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   

   out_sp_desc = gSASc.SASDGetValue(rcode, "SP_DESC")
   out_model_code = gSASc.SASDGetValue(rcode, "MODEL_CODE")
   out_model_name = gSASc.SASDGetValue(rcode, "MODEL_NAME")
   out_LUBRICATE_CYCLE = gSASc.SASDGetValue(rcode, "LUBRICATE_CYCLE")
   out_fuel_consumtion = gSASc.SASDGetValue(rcode, "FULE_CONSUMTION")
   out_remark = gSASc.SASDGetValue(rcode, "REMARK")
   out_status = gSASc.SASDGetValue(rcode, "STATUS")

   out_detail_type_n = gSASc.SASDGetValue(rcode, "DETAIL_TYPE_2")
   out_service_code_n = gSASc.SASDGetValue(rcode, "SERVICE_CODE_2")
   out_service_desc_n = gSASc.SASDGetValue(rcode, "SERVICE_DESC_2")

   out_detail_type_p = gSASc.SASDGetValue(rcode, "DETAIL_TYPE_3")
   out_service_code_p = gSASc.SASDGetValue(rcode, "SERVICE_CODE_3")
   out_make_code_p = gSASc.SASDGetValue(rcode, "MAKE_CODE_3")
   out_part_code_p = gSASc.SASDGetValue(rcode, "PART_CODE_3")
   out_part_name_p = gSASc.SASDGetValue(rcode, "PART_NAME_3")
   out_amount_p = gSASc.SASDGetValue(rcode, "AMOUNT_3")
   out_unit_short_name_p = gSASc.SASDGetValue(rcode, "UNIT_SHORT_NAME_3")
   out_part_type_code_p = gSASc.SASDGetValue(rcode, "PART_TYPE_CODE_3")
   
   out_eq_make_code_m = gSASc.SASDGetValue(rcode, "EQ_MAKE_CODE_4")
   out_eq_make_name_m = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME_4")
   out_eq_model_code_m = gSASc.SASDGetValue(rcode, "EQ_MODEL_CODE_4")
   out_eq_model_name_m = gSASc.SASDGetValue(rcode, "EQ_MODEL_NAME_4")


   pDataH.FUEL_CONSUMTION = GetParam(out_fuel_consumtion, 1, blnEOF)
   pDataH.LUBRICATE_CYCLE = GetParam(out_LUBRICATE_CYCLE, 1, blnEOF)
   pDataH.MODEL_CODE = GetParam(out_model_code, 1, blnEOF)
   pDataH.MODEL_NAME = GetParam(out_model_name, 1, blnEOF)
   pDataH.REMARK = GetParam(out_remark, 1, blnEOF)
   pDataH.SP_DESC = GetParam(out_sp_desc, 1, blnEOF)
   pDataH.Status = GetParam(out_status, 1, blnEOF)
   
   mReportH.FUEL_CONSUMTION = pDataH.FUEL_CONSUMTION
   mReportH.LUBRICATE_CYCLE = pDataH.LUBRICATE_CYCLE
   mReportH.MODEL_CODE = pDataH.MODEL_CODE
   mReportH.MODEL_NAME = pDataH.MODEL_NAME
   mReportH.REMARK = pDataH.REMARK
   mReportH.SP_DESC = pDataH.SP_DESC
   mReportH.Status = pDataH.Status
   

   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.fontSize = 12 'G_FONTSIZEDETAIL
   mVSP.fontBold = G_FONTBOLDDETAIL
   
   '/* Print N */
   RowCount = Val(gSASc.SASDGetValue(rcode, "ROW_COUNT_2"))
   
   ReDim lngTemp(C_COL_COUNT_N) As Long
   For i = LBound(lngTemp()) To UBound(lngTemp())
      lngTemp(i) = 1
   Next i
   For row = 1 To RowCount
      Call ClearTempdataN(pDataN)

      pDataN.DETAIL_TYPE = GetParam(out_detail_type_n, lngTemp(0), blnEOF)
      pDataN.SERVICE_CODE = GetParam(out_service_code_n, lngTemp(1), blnEOF)
      pDataN.SERVICE_DESC = GetParam(out_service_desc_n, lngTemp(2), blnEOF)
      
      Call GetDataN(pDataN)
      Call PrintDetailN(row)

   Next row

   mVSP.FreeLine
   
   '/* Print P */
   RowCount = Val(gSASc.SASDGetValue(rcode, "ROW_COUNT_3"))
   
   ReDim lngTemp(C_COL_COUNT_P) As Long
   For i = LBound(lngTemp()) To UBound(lngTemp())
      lngTemp(i) = 1
   Next i
   mblPrintHeaderP = True
   For row = 1 To RowCount
      Call ClearTempdataP(pDataP)

      pDataP.amount = GetParam(out_amount_p, lngTemp(0), blnEOF)
      pDataP.DETAIL_TYPE = GetParam(out_detail_type_p, lngTemp(1), blnEOF)
      pDataP.make_code = GetParam(out_make_code_p, lngTemp(2), blnEOF)
      pDataP.PART_CODE = GetParam(out_part_code_p, lngTemp(3), blnEOF)
      pDataP.PART_NAME = GetParam(out_part_name_p, lngTemp(4), blnEOF)
      pDataP.PART_TYPE_CODE = GetParam(out_part_type_code_p, lngTemp(5), blnEOF)
      pDataP.SERVICE_CODE = GetParam(out_service_code_p, lngTemp(6), blnEOF)
      pDataP.UNIT_SHORT_NAME = GetParam(out_unit_short_name_p, lngTemp(7), blnEOF)

      Call GetDataP(pDataP)
      Call PrintDetailP(row)
      mLastYofP = mVSP.currentY
   Next row
   mblPrintHeaderP = False
   
   If RowCount > 0 Then
      Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 1, mStartYofHeaderP, mLastYofP) 'left line of P
      Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 3, mStartYofHeaderP, mLastYofP) 'right line of P
      Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'bottom line of P
   End If


   '/* Print M */
   RowCount = Val(gSASc.SASDGetValue(rcode, "ROW_COUNT_4"))
   
   mVSP.FreeLine
    
   ReDim lngTemp(C_COL_COUNT_M) As Long
   For i = LBound(lngTemp()) To UBound(lngTemp())
      lngTemp(i) = 1
   Next i
   mblPrintHeaderM = True
   For row = 1 To RowCount
      Call ClearTempdataM(pDataM)

      pDataM.EQ_MAKE_CODE = GetParam(out_eq_make_code_m, lngTemp(0), blnEOF)
      pDataM.EQ_MAKE_NAME = GetParam(out_eq_make_name_m, lngTemp(1), blnEOF)
      pDataM.EQ_MODEL_CODE = GetParam(out_eq_model_code_m, lngTemp(2), blnEOF)
      pDataM.EQ_MODEL_NAME = GetParam(out_eq_model_name_m, lngTemp(3), blnEOF)
      
      Call GetDataM(pDataM)
      Call PrintDetailM(row)
      
   Next row
   mblPrintHeaderM = False
   
   If RowCount > 0 Then
      Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'bottom line of M
   End If
   
   
   mVSP.EndDoc
   
   Preview_Report = True



BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub ClearTempdataN(pDataN As N_OutputType)
On Error GoTo ErrHandle

   pDataN.DETAIL_TYPE = ""
   pDataN.SERVICE_CODE = ""
   pDataN.SERVICE_DESC = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTempdataN")
   err.Raise gErrhandler.LastErrNo, "ClearTempdataN", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTempdataM(pDataM As M_OutputType)
On Error GoTo ErrHandle

   pDataM.EQ_MAKE_CODE = ""
   pDataM.EQ_MAKE_NAME = ""
   pDataM.EQ_MODEL_CODE = ""
   pDataM.EQ_MODEL_NAME = ""
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTempdataM")
   err.Raise gErrhandler.LastErrNo, "ClearTempdataM", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTempdataP(pDataP As P_OutputType)
On Error GoTo ErrHandle

   pDataP.amount = ""
   pDataP.DETAIL_TYPE = ""
   pDataP.make_code = ""
   pDataP.PART_CODE = ""
   pDataP.PART_NAME = ""
   pDataP.PART_TYPE_CODE = ""
   pDataP.SERVICE_CODE = ""
   pDataP.UNIT_SHORT_NAME = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTempdataP")
   err.Raise gErrhandler.LastErrNo, "ClearTempdataP", gErrhandler.LastErrMsg
End Sub


Private Sub PrintDetailN(No As Long)
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String

   
   If mReportN.SERVICE_CODE = mPreviousServiceCodeN Then
      sDetail = "||" & mReportN.SERVICE_DESC & VSP_NEW_LINE
   Else
      sDetail = "|รหัส" & space$(2) & mReportN.SERVICE_CODE & "|" & mReportN.SERVICE_DESC & VSP_NEW_LINE
   End If
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .fontBold
   lngFSize = .fontSize
   tblBorder = .TableBorder
'***************************************************

   .FontName = G_FONTNAMEDETAIL
   .fontBold = G_FONTBOLDDETAIL
   .fontSize = 12 'G_FONTSIZEDETAIL
   
   .TableBorder = tbNone
   
   .FontUnderline = True
   If No = 1 Then
      Call .AddTable(CONST_FORMAT_LIST_TYPE, "", "รายการที่ตรวจสอบ/ปรับเปลี่ยน ส่วนเครื่องจักรกล|", mCol)
   Else
      If mPreviousDetailTypeN <> mReportN.DETAIL_TYPE Then
         If mblPrintHeadToolN = False Then
            mVSP.FreeLine
            Call .AddTable(CONST_FORMAT_LIST_TYPE, "", "รายการที่ตรวจสอบ/ปรับเปลี่ยน ส่วนอุปกรณ์ติดรถ|", mCol)
            mblPrintHeadToolN = True
         End If
      End If
   End If
   .FontUnderline = False
   
   Call .AddTable(CONST_FORMAT_N, "", sDetail, mCol)
      
'*******************คืนค่า**************************
   .fontBold = blnFBold
   .fontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
  
  mPreviousServiceCodeN = mReportN.SERVICE_CODE
  mPreviousDetailTypeN = mReportN.DETAIL_TYPE
  
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailN")
   err.Raise gErrhandler.LastErrNo, "PrintDetailN", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetailM(No As Long)
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String

Dim tmpFormat As String



   sDetail = mReportM.EQ_MAKE_CODE & "|" & mReportM.EQ_MAKE_NAME & "|" & mReportM.EQ_MODEL_CODE & "|" & mReportM.EQ_MODEL_NAME & VSP_NEW_LINE
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .fontBold
   lngFSize = .fontSize
   tblBorder = .TableBorder
'***************************************************

   .FontName = G_FONTNAMEDETAIL
   .fontBold = G_FONTBOLDDETAIL
   .fontSize = 12 'G_FONTSIZEDETAIL
   
   .TableBorder = tbNone
   If No = 1 Then
   
   
      '/* Check newpage before print M (Protect print headerM 2 time/page)
       tmpFormat = VSP_CalTable(CONST_FORMAT_LIST_TYPE, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE)
      .CalcTable = tmpFormat & "กำหนดรูปแบบบริการหล่อลื่นกับรุ่นและยี่ห้อ|"
      If .currentY + .TextHei > .PageHeight - .MarginBottom Then 'check more than bottom
         mblnPrintHeader = False
      End If
      '*/
   
   
      .FontUnderline = True
      Call .AddTable(CONST_FORMAT_LIST_TYPE, "", "กำหนดรูปแบบบริการหล่อลื่นกับรุ่นและยี่ห้อ|", mCol)
      mLastYofM = mVSP.currentY
      .FontUnderline = False
      
      mblnPrintHeader = True
      
      
'      '/* Check newpage before print HeaderM (Protect print headerM 2 time/page)
'       tmpFormat = VSP_CalTable(CONST_FORMAT_LIST_TYPE, .PageWidth - .MarginLeft - .MarginRight, mCol)
'      .CalcTable = tmpFormat & "รหัสยี่ห้อ|ชื่อยี่ห้อ|รหัสรุ่น|ชื่อรุ่น;"
'      If .currentY + .TextHei > .PageHeight - .MarginBottom Then 'check more than bottom
'         mStartYofHeaderM = .currentY
'      Else
'         Call PrintHeaderTable
'      End If
'      '*/
      Call PrintHeaderTable
      
      
   End If
   
   mLastYofM = mVSP.currentY
   Call .AddTable(CONST_FORMAT_TABLE_DETAIL_M, "", sDetail, mCol)
   mLastYofM = mVSP.currentY
      
'*******************คืนค่า**************************
   .fontBold = blnFBold
   .fontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
  
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailM")
   err.Raise gErrhandler.LastErrNo, "PrintDetailM", gErrhandler.LastErrMsg
End Sub



Private Sub PrintDetailP(No As Long)
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String
Dim strTemp As String
Dim tmpFormat As String




   If mReportP.DETAIL_TYPE = DETAIL_TYPE_EQUIPMENT_FLAG Then
      strTemp = DETAIL_TYPE_EQUIPMENT
   Else
      strTemp = DETAIL_TYPE_TOOL
   End If
   
   If mPreviousServiceCodeP = mReportP.SERVICE_CODE Then
      sDetail = "|" & strTemp & "|" & mReportP.make_code & "|" & mReportP.PART_CODE & "|" & mReportP.PART_NAME & "|" & mReportP.amount & "|" & mReportP.UNIT_SHORT_NAME & "|" & mReportP.PART_TYPE_CODE
   Else
      sDetail = mReportP.SERVICE_CODE & "|" & strTemp & "|" & mReportP.make_code & "|" & mReportP.PART_CODE & "|" & mReportP.PART_NAME & "|" & mReportP.amount & "|" & mReportP.UNIT_SHORT_NAME & "|" & mReportP.PART_TYPE_CODE
   End If
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .fontBold
   lngFSize = .fontSize
   tblBorder = .TableBorder
'***************************************************

   .FontName = G_FONTNAMEDETAIL
   .fontBold = G_FONTBOLDDETAIL
   .fontSize = 12 'G_FONTSIZEDETAIL
   
   .TableBorder = tbNone
   
   If No = 1 Then
   
   '/* Check newpage before print P (Protect print headerP 2 time/page)
       tmpFormat = VSP_CalTable(CONST_FORMAT_LIST_TYPE, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE)
      .CalcTable = tmpFormat & "รายการอะไหล่|"
      If .currentY + .TextHei > .PageHeight - .MarginBottom Then 'check more than bottom
         mblnPrintHeader = False
      End If
   '*/
   
      .FontUnderline = True
      Call .AddTable(CONST_FORMAT_LIST_TYPE, "", "รายการอะไหล่|", mCol)
      mLastYofP = mVSP.currentY
      .FontUnderline = False
      
      mblnPrintHeader = True
      
'      '/* Check newpage before print HeaderP (Protect print headerP 2 time/page)
'       tmpFormat = VSP_CalTable(CONST_FORMAT_LIST_TYPE, .PageWidth - .MarginLeft - .MarginRight, mCol)
'      .CalcTable = tmpFormat & "รหัสบริการ|ประเภท|รหัสยี่ห้อ|หมายเลข|ชื่อ|จำนวน|หน่วยนับ|รหัสประเภท;"
'      If .currentY + .TextHei > .PageHeight - .MarginBottom Then 'check more than bottom
'         mStartYofHeaderP = .currentY
'      Else
'         Call PrintHeaderTable
'      End If
'      '*/
      
      Call PrintHeaderTable
   
   End If
   
   mLastYofP = mVSP.currentY
   Call .AddTable(CONST_FORMAT_TABLE_DETAIL_P, "", sDetail, mCol)
   mLastYofP = mVSP.currentY
      
'*******************คืนค่า**************************
   .fontBold = blnFBold
   .fontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
  
  mPreviousServiceCodeP = mReportP.SERVICE_CODE
  
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailP")
   err.Raise gErrhandler.LastErrNo, "PrintDetailP", gErrhandler.LastErrMsg
End Sub









Private Function GetDataN(pDataN As N_OutputType)
On Error GoTo ErrHandle
   GetDataN = False

   mReportN.DETAIL_TYPE = pDataN.DETAIL_TYPE
   mReportN.SERVICE_CODE = pDataN.SERVICE_CODE
   mReportN.SERVICE_DESC = pDataN.SERVICE_DESC

   GetDataN = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataN")
   err.Raise gErrhandler.LastErrNo, "GetDataN", gErrhandler.LastErrMsg
End Function

Private Function GetDataM(pDataM As M_OutputType)
On Error GoTo ErrHandle
   GetDataM = False
   
   
   mReportM.EQ_MAKE_CODE = pDataM.EQ_MAKE_CODE
   mReportM.EQ_MAKE_NAME = pDataM.EQ_MAKE_NAME
   mReportM.EQ_MODEL_CODE = pDataM.EQ_MODEL_CODE
   mReportM.EQ_MODEL_NAME = pDataM.EQ_MODEL_NAME
   
  
   GetDataM = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataM")
   err.Raise gErrhandler.LastErrNo, "GetDataM", gErrhandler.LastErrMsg
End Function

Private Function GetDataP(pDataP As P_OutputType)
On Error GoTo ErrHandle
   GetDataP = False
   
   
   pDataP.amount = Format_Number(pDataP.amount, 0)

   mReportP.amount = pDataP.amount
   mReportP.DETAIL_TYPE = pDataP.DETAIL_TYPE
   mReportP.make_code = pDataP.make_code
   mReportP.PART_CODE = pDataP.PART_CODE
   mReportP.PART_NAME = pDataP.PART_NAME
   mReportP.PART_TYPE_CODE = pDataP.PART_TYPE_CODE
   mReportP.SERVICE_CODE = pDataP.SERVICE_CODE
   mReportP.UNIT_SHORT_NAME = pDataP.UNIT_SHORT_NAME
   
   
   GetDataP = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataP")
   err.Raise gErrhandler.LastErrNo, "GetDataP", gErrhandler.LastErrMsg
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




Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   If mblPrintHeaderP Then
      Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 1, mStartYofHeaderP, mLastYofP)
      Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 3, mStartYofHeaderP, mLastYofP)
      Call mVSP.DrawLine(mVSP.MarginLeft, mLastYofP, mVSP.PageWidth - mVSP.MarginRight, mLastYofP) 'bottom line of P
   Else 'M
      Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 1, mStartYofHeaderM, mLastYofM)
      Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 3, mStartYofHeaderM, mLastYofM)
      Call mVSP.DrawLine(mVSP.MarginLeft, mLastYofM, mVSP.PageWidth - mVSP.MarginRight, mLastYofM) 'bottom line of M
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strTemp As String
Dim blUnderline As Boolean

   If Not mblnNewPage Then GoTo BEFORE_EXIT
   
   
   blUnderline = mVSP.FontUnderline
   
   mVSP.FontUnderline = False
   
   
   Call PrintHeaderReport
     
   Call PrintHeaderTable
   
   
   mVSP.FontUnderline = blUnderline
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub


Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim sCaption4 As String
Dim pStartYofHead As Double

   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   sCaption2 = "รหัส" & space$(2) & mReportH.MODEL_CODE & "|" & "ชื่อ" & space$(2) & mReportH.MODEL_NAME & "|" & "ชนิดเครื่องจักรกล" & space$(2) & mReportH.SP_DESC & VSP_NEW_LINE
   sCaption3 = "รอบบริการ" & space$(2) & mReportH.LUBRICATE_CYCLE & "|" & "ค่ามาตรฐานการใช้น้ำมัน" & space$(2) & Format$(mReportH.FUEL_CONSUMTION, "0.0000") & space$(2) & "(กม./ชม.วัน ต่อลิตร)|" & VSP_NEW_LINE
   sCaption4 = "หมายเหตุ" & space$(2) & mReportH.REMARK & "||" & VSP_NEW_LINE

   With mVSP
      
   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
     
   .TableBorder = tbNone
     
   .FontName = G_FONTNAMETOP
   .fontSize = G_FONTSIZETOP
   .fontBold = G_FONTBOLDTOP
     
    Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol)
    
   .FontName = G_FONTNAMEPAGEDATE
   .fontSize = 12 'G_FONTSIZEPAGEDATE
   .fontBold = G_FONTBOLDPAGEDATE
   
   pStartYofHead = .currentY
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header
   Call .AddTable(CONST_FORMAT_HEADER_REPORT1, "", sCaption2, mCol)
   Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption3, mCol)
   Call .AddTable(CONST_FORMAT_HEADER_REPORT3, "", sCaption4, mCol)
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of header
   Call .DrawLine(.MarginLeft, pStartYofHead, .MarginLeft, .currentY)  'left line of header
   Call .DrawLine(.PageWidth - .MarginRight, pStartYofHead, .PageWidth - .MarginRight, .currentY) 'right line of header
      
   .fontSize = lngFSize
   .fontBold = blnFBold
   .TableBorder = tblBorder

   .currentY = .currentY + 200

End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub


Private Function PrintHeaderTable()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim lngLineSpacing As Long

With mVSP


   If Not mblnPrintHeader Then GoTo BEFORE_EXIT

   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
   lngLineSpacing = .LineSpacing
   
   .FontName = G_FONTNAMEHEADER
   .fontSize = 12 'G_FONTSIZEHEADER
   .fontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbAll
   
   
   If mblPrintHeaderP Then
      mStartYofHeaderP = .currentY
      If .currentY + .TextHei < .PageHeight - .MarginBottom Then 'check more than bottom
         sCaption = "รหัสบริการ|ประเภท|รหัสยี่ห้อ|หมายเลข|ชื่อ|จำนวน|หน่วยนับ|รหัสประเภท" & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_TABLE_P, "", sCaption, mCol)
      End If
   
   ElseIf mblPrintHeaderM Then
   
      mStartYofHeaderM = .currentY
      
      sCaption = "รหัสยี่ห้อ|ชื่อยี่ห้อ|รหัสรุ่น|ชื่อรุ่น" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_TABLE_M, "", sCaption, mCol)

   
   End If
   
   
   
   .LineSpacing = lngLineSpacing
   .fontSize = lngFSize
   .fontBold = blnFBold
   .TableBorder = tblBorder
   
End With

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Function

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

   With mVSP
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .PaperSize = pprA4
      .Orientation = orPortrait
      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub





