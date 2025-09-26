VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF404"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF404"
Private Const REPORT_NAME As String = "รายงานความก้าวหน้าของการซ่อมเครื่องจักร/ยานพาหนะ/อุปกรณ์ ประจำวัน"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray
Private mCArrReportQ As CGrdArray
Private mCArrReportR As CGrdArray

Private mCol() As Long
Private mBudgetEquipTypeDesc  As String

Private mLastYofPage As Double 'Y position after print record each page
Private mStartYofRect As Double 'Y position of draw Recttangle
Private mStartYofHeader As Double
Private mStartYofHeader2 As Double
Private mblPrintLeftLine As Boolean
Private mStartYofPageNo As Double

Private mLastYofHeader As Double
Private mblNewpageAfterAddTable As Boolean



Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"

'/* Varible for service E4_GetProgReport return */
Private mPROG_REPORT_ID As String
Private mOrg_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mREPORT_DATE As String
Private mPeriod As String
Private mREPORTER_NAME As String
Private mREPORTER_DATE As String
Private mRemark As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME As String

Private Const CONST_N_COLCOUNT = 16
Private Const CONST_N_REPAIR_REQ_ID = 0
Private Const CONST_N_REPAIR_REQ_DOC_NO = 1
Private Const CONST_N_DOH_ID = 2
Private Const CONST_N_DOH_NO = 3
Private Const CONST_N_EQ_MAKE_CODE = 4
Private Const CONST_N_EQ_MAKE_NAME = 5
Private Const CONST_N_EQ_MODEL_CODE = 6
Private Const CONST_N_EQ_MODEL_NAME = 7
Private Const CONST_N_REPAIR_TYPE_ID = 8
Private Const CONST_N_REPAIR_TYPE_CODE = 9
Private Const CONST_N_REPAIR_TYPE_NAME = 10
Private Const CONST_N_IN_REPAIR_DATE = 11
Private Const CONST_N_SUM_FAIL_DAY = 12
Private Const CONST_N_PROG_REPAIR_CODE = 13
Private Const CONST_N_PROG_REPAIR_NAME = 14
Private Const CONST_N_EST_FINISH_DATE = 15


Private Const CONST_Q_COLCOUNT = 5
Private Const CONST_Q_REPAIR_REQ_ID = 0
Private Const CONST_Q_EQ_SYSTEM_ID = 1
Private Const CONST_Q_EQ_SYSTEM_CODE = 2
Private Const CONST_Q_EQ_SYSTEM_NAME = 3
Private Const CONST_Q_FLAG_PRINTED = 4

Private Const CONST_R_COLCOUNT = 5
Private Const CONST_R_REPAIR_REQ_ID = 0
Private Const CONST_R_PART_REQ_ID = 1
Private Const CONST_R_PART_REQ_DOC_NO = 2
Private Const CONST_R_PART_REQ_DOC_DATE = 3
Private Const CONST_R_FLAG_PRINTED = 4









Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CGrdArray
   Set mCArrReportQ = New CGrdArray
   Set mCArrReportR = New CGrdArray
   
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrReportQ.init (CONST_Q_COLCOUNT)
   mCArrReportR.init (CONST_R_COLCOUNT)
   
   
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
   Set mCArrReportQ = Nothing
   Set mCArrReportR = Nothing
   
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

Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim i As Long
Dim pDataN() As String
Dim pDataQ() As String
Dim pDataR() As String
Dim sData As String

   GetData = False

   mCArrReportN.Clear
   mCArrReportQ.Clear
   mCArrReportR.Clear

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT

   Select Case mParam("SERVICE_OPTION")
   Case CONST_SERVICE_OPTION_ENTER
      If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", DateDMY2YMD(mParam("REPORT_DATE"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_SEARCH
      If Not SASDAddVar(gSASc, pSASD, "PROG_REPORT_ID", mParam("PROG_REPORT_ID")) Then GoTo BEFORE_EXIT
   End Select
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_GetProgReport", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_List(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   mPROG_REPORT_ID = gSASc.SASDGetValue(rcode, "PROG_REPORT_ID")
   mOrg_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   mORG_CODE_SCODE = Format_OrgAddress(gSASc.SASDGetValue(rcode, "ORG_CODE_SCODE"), True)
   mOrg_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
   mREPORT_DATE = UserDateToThai(gSASc.SASDGetValue(rcode, "REPORT_DATE"), True)
   mPeriod = gSASc.SASDGetValue(rcode, "PERIOD")
   mREPORTER_NAME = gSASc.SASDGetValue(rcode, "REPORTER_NAME")
   mREPORTER_DATE = UserDateToThai(gSASc.SASDGetValue(rcode, "REPORTER_DATE"), True)
   
   mRemark = gSASc.SASDGetValue(rcode, "REMARK")
   mCREATE_USER = gSASc.SASDGetValue(rcode, "CREATE_USER")
   mCREATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   mUPDATE_USER = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   mUPDATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))

   
   RowCount = val(gSASc.SASDGetValue(rcode, "ROW_COUNT_N"))
   
   
   ReDim pDataN(CONST_N_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataN(CONST_N_DOH_NO) = Format_Machine(gSASc.SASDGetValue(rcode, "DOH_NO" & "[" & i & "]"), True)
      
      pDataN(CONST_N_IN_REPAIR_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "IN_REPAIR_DATE" & "[" & i & "]"), True)
      pDataN(CONST_N_SUM_FAIL_DAY) = gSASc.SASDGetValue(rcode, "SUM_REPAIR_DAY" & "[" & i & "]")
      pDataN(CONST_N_PROG_REPAIR_NAME) = gSASc.SASDGetValue(rcode, "PROG_REPAIR_NAME" & "[" & i & "]")
      pDataN(CONST_N_EST_FINISH_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "EST_FINISH_DATE" & "[" & i & "]"))
      pDataN(CONST_N_REPAIR_REQ_DOC_NO) = gSASc.SASDGetValue(rcode, "REPAIR_REQ_DOC_NO" & "[" & i & "]")
      pDataN(CONST_N_REPAIR_REQ_ID) = gSASc.SASDGetValue(rcode, "N_REPAIR_REQ_ID" & "[" & i & "]")
      pDataN(CONST_N_DOH_ID) = gSASc.SASDGetValue(rcode, "DOH_ID" & "[" & i & "]")
      pDataN(CONST_N_EQ_MAKE_CODE) = gSASc.SASDGetValue(rcode, "EQ_MAKE_CODE" & "[" & i & "]")
      pDataN(CONST_N_EQ_MAKE_NAME) = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME" & "[" & i & "]")
      pDataN(CONST_N_EQ_MODEL_CODE) = gSASc.SASDGetValue(rcode, "EQ_MODEL_CODE" & "[" & i & "]")
      pDataN(CONST_N_EQ_MODEL_NAME) = gSASc.SASDGetValue(rcode, "EQ_MODEL_NAME" & "[" & i & "]")
      pDataN(CONST_N_PROG_REPAIR_CODE) = gSASc.SASDGetValue(rcode, "PROG_REPAIR_CODE" & "[" & i & "]")
      pDataN(CONST_N_REPAIR_TYPE_ID) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_ID" & "[" & i & "]")
      pDataN(CONST_N_REPAIR_TYPE_CODE) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_CODE" & "[" & i & "]")
      pDataN(CONST_N_REPAIR_TYPE_NAME) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_NAME" & "[" & i & "]")
      mCArrReportN.Add pDataN
   Next i

   RowCount = val(gSASc.SASDGetValue(rcode, "ROW_COUNT_Q"))
   ReDim pDataQ(CONST_Q_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataQ(CONST_Q_EQ_SYSTEM_CODE) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_CODE" & "[" & i & "]")
      pDataQ(CONST_Q_EQ_SYSTEM_NAME) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_NAME" & "[" & i & "]")
      pDataQ(CONST_Q_REPAIR_REQ_ID) = gSASc.SASDGetValue(rcode, "Q_REPAIR_REQ_ID" & "[" & i & "]")
      pDataQ(CONST_Q_EQ_SYSTEM_ID) = gSASc.SASDGetValue(rcode, "EQ_SYSTEM_ID" & "[" & i & "]")
      
      mCArrReportQ.Add pDataQ
   Next i

   RowCount = val(gSASc.SASDGetValue(rcode, "ROW_COUNT_R"))
   ReDim pDataR(CONST_R_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataR(CONST_R_PART_REQ_DOC_NO) = gSASc.SASDGetValue(rcode, "PART_REQ_DOC_NO" & "[" & i & "]")
      pDataR(CONST_R_PART_REQ_DOC_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "PART_REQ_DOC_DATE" & "[" & i & "]"), True)
      pDataR(CONST_R_REPAIR_REQ_ID) = gSASc.SASDGetValue(rcode, "R_REPAIR_REQ_ID" & "[" & i & "]")
      pDataR(CONST_R_PART_REQ_ID) = gSASc.SASDGetValue(rcode, "PART_REQ_ID" & "[" & i & "]")
      mCArrReportR.Add pDataR
   Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMainData")
   err.Raise gErrhandler.LastErrNo, "GetMainData", gErrhandler.LastErrMsg
End Function






Private Function MaxRecord(ByVal pCArr1 As CGrdArray, ByVal pCArr2 As CGrdArray, ByVal pCArr3 As CGrdArray) As Long
On Error GoTo ErrHandle
Dim count1 As Long
Dim count2 As Long
Dim count3 As Long

Dim lngMax As Long

   
   count1 = pCArr1.ItemCount
   count2 = pCArr2.ItemCount
   count3 = pCArr3.ItemCount
   
   
   If count1 >= count2 Then
      If count1 >= count3 Then
         lngMax = count1
      ElseIf count1 < count3 Then
         lngMax = count3
      End If
   ElseIf count1 < count2 Then
      If count2 >= count3 Then
         lngMax = count2
      ElseIf count2 < count3 Then
         lngMax = count3
      End If
   End If
   
   

   
   MaxRecord = lngMax
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MaxRecord")
   err.Raise gErrhandler.LastErrNo, "MaxRecord", gErrhandler.LastErrMsg
End Function

Private Sub PrintSameRepairReqID(ByVal pRepairReqID As String, ByVal pStrPrintN As String, ByVal pStrFormat As String)
On Error GoTo ErrHandle
Dim i As Long
Dim strPrintQ As String
Dim strPrintR As String
Dim startYOfN As Double 'Y position before print N data
Dim blPrintN As Boolean
Dim penStyle As PenStyleSettings
Dim lastYofN As Double
Dim lastYofQ As Double
Dim lastYofR As Double
Dim LastY As Double
Dim YofCurrentN As Double

Dim PageN As Integer
Dim PageR As Integer
Dim PageQ As Integer

Dim PageBeforeN As Integer

   
With mVSP
   
   
   startYOfN = .currentY
   
   penStyle = .penStyle
   
   YofCurrentN = .currentY
   mLastYofPage = .currentY
   
   PageBeforeN = .CurrentPage
'''   Call .AddTable(pStrFormat, "", pStrPrintN & "||" & "|" & "||" & "|", mCol)
   Call .AddTable_MAdj(pStrFormat, pStrPrintN & "||" & "|" & "||" & "|", mCol, "0|0.9|0.9|0|0|0|0|0.9|0|0|0|0.9|0|0|0")
   PageN = .CurrentPage
   

   
   lastYofN = .currentY
   
'   LastY = YofCurrentN
   
   If PageBeforeN <> .CurrentPage Then 'Occur Newpage after Print N
      LastY = mLastYofHeader
      YofCurrentN = mLastYofHeader '26/10/2004
   Else
      LastY = YofCurrentN
   End If
   
   PageN = .CurrentPage
   PageQ = .CurrentPage
   PageR = .CurrentPage
   
   
   '/* print  Q
   For i = 1 To mCArrReportQ.ItemCount
      If mCArrReportQ(i, CONST_Q_FLAG_PRINTED) <> FLAG_Y Then
         If pRepairReqID = mCArrReportQ(i, CONST_Q_REPAIR_REQ_ID) Then
            strPrintQ = mCArrReportQ(i, CONST_Q_EQ_SYSTEM_CODE) & "|" & mCArrReportQ(i, CONST_Q_EQ_SYSTEM_NAME)
            mCArrReportQ(i, CONST_Q_FLAG_PRINTED) = FLAG_Y
            

            .currentY = LastY
'''            Call .AddTable(pStrFormat, "", "||||||||" & "||" & strPrintQ & "||" & "|", mCol)
            Call .AddTable_MAdj(pStrFormat, "||||||||" & "||" & strPrintQ & "||" & "|", mCol, "0|0.9|0.9|0|0|0|0|0.9|0|0|0|0.9|0|0|0")
            LastY = .currentY
            
            mLastYofPage = .currentY
            
            PageQ = .CurrentPage

         End If
      End If
   Next i
   
   lastYofQ = .currentY
   
 
   If PageQ <= PageN Then
      LastY = YofCurrentN
   Else 'Occur new page after Print Q
      LastY = mLastYofHeader
   End If

   '/* print  R
   For i = 1 To mCArrReportR.ItemCount
      If mCArrReportR(i, CONST_R_FLAG_PRINTED) <> FLAG_Y Then
         If pRepairReqID = mCArrReportR(i, CONST_R_REPAIR_REQ_ID) Then
            strPrintR = mCArrReportR(i, CONST_R_PART_REQ_DOC_NO) & "|" & mCArrReportR(i, CONST_R_PART_REQ_DOC_DATE)
            mCArrReportR(i, CONST_R_FLAG_PRINTED) = FLAG_Y

            .currentY = LastY
'''            Call .AddTable(pStrFormat, "", "||||||||" & "||" & "|" & "||" & strPrintR, mCol)
            Call .AddTable_MAdj(pStrFormat, "||||||||" & "||" & "|" & "||" & strPrintR, mCol, "0|0.9|0.9|0|0|0|0|0.9|0|0|0|0.9|0|0|0")
            LastY = .currentY

            mLastYofPage = .currentY

            PageR = .CurrentPage
         End If
      End If
   Next i
   lastYofR = .currentY
   
   
   '/* find MaximumY(N,Q,R) for print split line  */
   
   If PageN = PageQ And PageQ = PageR Then 'Case Print N,R,Q in same page
      If lastYofN >= lastYofQ Then
         If lastYofN >= lastYofR Then
            .currentY = lastYofN
         ElseIf lastYofN < lastYofR Then
            .currentY = lastYofR
         End If
      ElseIf lastYofN < lastYofQ Then
         If lastYofQ >= lastYofR Then
            .currentY = lastYofQ
         ElseIf lastYofQ < lastYofR Then
            .currentY = lastYofR
         End If
      End If
   Else 'Case New Page between addTable of N,R,Q
      If PageN >= PageQ Then
         If PageN > PageR Then
            .currentY = lastYofN
         ElseIf PageN < PageR Then
            .currentY = lastYofR
         ElseIf PageN = PageR Then
            If lastYofN >= lastYofR Then
               .currentY = lastYofN
            ElseIf lastYofN < lastYofR Then
               .currentY = lastYofR
            End If
         End If
      ElseIf PageN < PageQ Then
         If PageQ > PageR Then
            .currentY = lastYofQ
         ElseIf PageQ < PageR Then
            .currentY = lastYofR
         ElseIf PageQ = PageR Then
            If lastYofQ >= lastYofR Then
            .currentY = lastYofQ
            ElseIf lastYofQ < lastYofR Then
               .currentY = lastYofR
            End If
         End If
      End If
      
   End If
   
   .penStyle = psDot
    Call DrawLineHorizonSpecial(mVSP, mCol, pStrFormat, 1, 9) 'line split each REPAIR_REQ_ID
    Call DrawLineHorizonSpecial(mVSP, mCol, pStrFormat, 11, 12) 'line split each REPAIR_REQ_ID
    Call DrawLineHorizonSpecial(mVSP, mCol, pStrFormat, 14, 15) 'line split each REPAIR_REQ_ID
   .penStyle = penStyle

   mLastYofPage = .currentY

End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSameRepairReqID")
   err.Raise gErrhandler.LastErrNo, "PrintSameRepairReqID", gErrhandler.LastErrMsg
End Sub

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim strprint As String
Dim strFormat As String
Dim i As Long
Dim strPrintN As String

Dim page As Integer
   
Dim startYofRemark As Double

Dim LastY As Double

   
   Operate = False

   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   
With mVSP
   .PaperSize = pprA4
   .Orientation = orLandscape
   .MarginLeft = 400 'G_MARGINLEFT
   .MarginRight = 400 'G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .StartDoc (True)

   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
  
   
   '           "^!4|^!10|^!13|^!9|^!5|^!5|^!4|^!10|^!9|^!1|^!4|^!11|^!1|^!7|^!7;" '15 cols
   strFormat = "^!4|<!10|<!15|^!7|>!5|^!5|^!4|<!12|^!7|^!1|^!4|<!11|^!1|<!7|^!7" & VSP_NEW_LINE '15 cols
   
   mblPrintLeftLine = True
   For i = 1 To mCArrReportN.ItemCount
      strPrintN = i & "|" & _
               mCArrReportN(i, CONST_N_DOH_NO) & "   (" & mCArrReportN(i, CONST_N_REPAIR_REQ_DOC_NO) & ")|" & _
               mCArrReportN(i, CONST_N_EQ_MAKE_NAME) & " - " & mCArrReportN(i, CONST_N_EQ_MODEL_NAME) & "|" & _
               mCArrReportN(i, CONST_N_IN_REPAIR_DATE) & "|" & _
               mCArrReportN(i, CONST_N_SUM_FAIL_DAY) & "|" & _
               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
               mCArrReportN(i, CONST_N_PROG_REPAIR_CODE) & "|" & _
               mCArrReportN(i, CONST_N_PROG_REPAIR_NAME) & "|" & _
               mCArrReportN(i, CONST_N_EST_FINISH_DATE)
               LastY = .currentY
               
               Call PrintSameRepairReqID(mCArrReportN(i, CONST_N_REPAIR_REQ_ID), strPrintN, strFormat)
               
              
   Next i
   
   
   
 
   
   '/* ================ start Fix position ================= */
   
   If .currentY + 1500 > .PageHeightBeforeNewPage Then
      Call .NewPage
   End If
   .currentY = .PageHeight - .MarginBottom - 1500 - 200
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data
   
   mblPrintLeftLine = False
   
   
   
   'Draw line column of last page
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 8, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 9, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 10, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 11, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 12, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 13, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 14, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 15, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 16, mStartYofHeader, .currentY)
   
   
   .FontName = G_FONTNAMEBOTTOM
   .FontSize = 12 'G_FONTSIZEBOTTOM
   .FontBold = G_FONTBOLDBOTTOM
   
   
   .currentY = .currentY + 100
   
   startYofRemark = .currentY
   
   '           "^!4|<!10|<!13|^!9|>!5|^!5|^!4|<!10|^!9|^!1|^!4|<!11|^!1|<!7|^!7;" '15 cols
   strFormat = "<20|<50                                   |<16         |<14" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2) 'top line of remark
   strprint = "จำนวนที่จัดทำ จัดทำ 3 ชุด|หมายเหตุ|ลงชื่อ|หัวหน้าหน่วยปรับซ่อม" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   '         = "<20|<50                                   |<16      |<14;"
   strFormat = "<20|<50                                   |<1|^14|<1|<14" & VSP_NEW_LINE
   If mREPORTER_NAME = "-" Or mREPORTER_NAME = "" Then
      strprint = "ต้นฉบับ สำนักเครื่องกลและสื่อสาร||(|" & mREPORTER_NAME & "|)|ของหน่วยงาน" & VSP_NEW_LINE
   ElseIf mREPORTER_NAME <> "" Then
      strprint = "ต้นฉบับ สำนักเครื่องกลและสื่อสาร|||( " & mREPORTER_NAME & " )||ของหน่วยงาน" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)
   
   '           "^!4|<!10|<!13|^!9|>!5|^!5|^!4|<!10|^!9|^!1|^!4|<!11|^!1|<!7|^!7;" '15 cols
   strFormat = "<20|<50                                   |<16         |<14" & VSP_NEW_LINE
   strprint = "สำเนาฉบับที่ 1 สน.ทล./ศูนย์||ลงวันที่" & space$(8) & mREPORTER_DATE & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "สำเนาฉบับที่ 2 ผู้ทำรายงาน|||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2) 'bottom line of remark
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, startYofRemark, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, startYofRemark, .currentY)
   
   
   .currentY = startYofRemark + 340
   strprint = "|" & Left$(mRemark, 85) & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "|" & mID$(mRemark, 86, 85) & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "|" & mID$(mRemark, 171, 85) & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .EndDoc
   
   For page = 1 To .PageCount
      .StartOverlay page
      .currentY = mStartYofPageNo
      .currentX = (10.65 * 1440) '(10.54 * 1440)
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = 12 'G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      .Text = .PageCount
      
           
      .EndOverlay
   Next page
   
   
   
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
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   strFormat = "^!4|^!10|^!15|^!7|^!5|^!5|^!16|^!7|^!1|^!15|^!1|^!14" & VSP_NEW_LINE '12 cols
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 8) 'top line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 10, 10) 'top line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 12, 12) 'top line of Head
   
   mStartYofHeader = .currentY
   
   strprint = "ลำดับ|หมายเลขเครื่องจักรกล|ยี่ห้อ-รุ่น|วันที่เริ่มชำรุด|รวมวัน|ประเภท|ความก้าวหน้าของการซ่อม|วันที่คาดว่าจะ||ระบบที่ชำรุด-ซ่อม||ใบเบิกอะไหล่ที่ยังไม่ได้รับ" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 7, 7) 'line between Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 10, 10) 'line between Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 12, 12) 'line between Head
   
   mStartYofHeader2 = .currentY
   
   '            ^!4|^!10|^!15|^!7|^!5|^!5|^!16    |^!7|^!1|^!15    |^!1|^!14;" '12 cols
   strFormat = "^!4|^!10|^!15|^!7|^!5|^!5|^!4|^!12|^!7|^!1|^!4|^!11|^!1|^!7|^!7" & VSP_NEW_LINE '15 cols
   strprint = "ที่|(พ.6-01)|||ชำรุด|การซ่อม|รหัส|รายละเอียด|ซ่อมแล้วเสร็จ||รหัส|รายการ||เลขที่ พ.1-04|วันออกใบเบิก" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 9) 'bottom line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 11, 12) 'bottom line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 14, 15) 'bottom line of Head

   mLastYofHeader = .currentY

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

   If mblPrintLeftLine = True Then
      '           "^!4|^!10|^!15|^!7|^!5|^!5|^!4|^!12|^!7|^!1|^!4|^!11|^!1|^!7|^!7;" '15 cols
      strFormat = "^!4|<!10|<!15|^!7|>!5|^!5|^!4|<!12|^!7|^!1|^!4|<!11|^!1|<!7|^!7" & VSP_NEW_LINE '15 cols
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, mLastYofPage)
   End If
   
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

   mStartYofRect = .currentY

   strFormat = "<24|<63|<9|^4" & VSP_NEW_LINE
   strprint = "||แบบ พ.6-03|EA3" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   
   LastY = .currentY
   
   strprint = "|" & REPORT_NAME & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .currentY = LastY
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = 12 'G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   strprint = mBudgetEquipTypeDesc & "||กรมทางหลวง|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "||เริ่มใช้ 1 ต.ค. 2525|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   mStartYofRect = .currentY
   mStartYofPageNo = .currentY
   
   '           "<24|<63                 |<9|^4;"
   strFormat = "^24|^5|^41|^6|^1|^8|^2|<13" & VSP_NEW_LINE '8 cols
   strprint = "หน่วยงาน(สน.ทล.,แขวง,ศูนย์...ฯลฯ)|รหัส||งวด||วันที่ เดือน พ.ศ.||แผ่นที่" & space$(2) & .CurrentPage & space$(1) & "ของ" & space$(7) & "แผ่น" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   
   mStartYofRect = .currentY

   strprint = mOrg_Name & "|" & mORG_CODE_SCODE & "||" & mPeriod & "||" & mREPORT_DATE & "||สำเนาฉบับที่" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)

   .currentY = .currentY + 100

   PrintHeader
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub




