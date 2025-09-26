VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF305_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport

Private Const MODULE_NAME As String = "clsRptEMSF305_1"
Private Const REPORT_NAME As String = "ใบสั่งจ่ายน้ำมัน"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray

Private mCol() As Long
Private mP_SERVICE_TYPE_DESC As String
Private mBudgetEquipTypeDesc As String

'/* variable for service E3_GetPetrolReq return */
Private mPetrolReqID As String
Private mReqType As String
Private mDocNO As String
Private mOrgId As String
Private mDocDate As String
Private mF103No As String
Private mF103Date As String
Private mFromOrg As String
Private mToUser As String
Private mRequestOrg As String
Private mDohNo As String
Private mDOHCarNo As String
Private mLastMeter As String
Private mCurrentMeter As String
Private mRemark As String
Private mStatus As String
Private mRequestName As String
Private mRequestPosition As String
Private mApproveReqName As String
Private mApproveReqPosition As String
Private mApproveReqDate As String
Private mApprovePayName As String
Private mApprovePayDate As String
Private mPayDate As String
Private mPayName As String
Private mAccountDate As String
Private mAccountName As String
Private mReceiveName As String
Private mReceivePosition As String
Private mReceiveDate As String
Private mOrgCode As String
Private mOrgName As String
Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String

Private Const CONST_N_COL_COUNT = 8

Private Const CONST_N_PART_CODE = 0
Private Const CONST_N_PART_NAME = 1
Private Const CONST_N_PREV_QUANTITY = 2
Private Const CONST_N_PREV_DATE = 3
Private Const CONST_N_PETROL_QUANTITY = 4
Private Const CONST_N_UNIT_SHORT_NAME = 5
Private Const CONST_N_PRICE = 6
Private Const CONST_N_REQ_DESC = 7


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CGrdArray
   mCArrReportN.init (CONST_N_COL_COUNT)
   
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
   Dim cls As clsPipeData
   Dim strTmp As String
   
   GetData = False
   
   strServiceName = "E7_GetPetrolReq"
   
   mCArrReportN.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mParam("ORG_ID")) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", mParam("BUDGET_TYPE")) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mParam("DOC_NO")) Then
      GoTo BEFORE_EXIT
   End If
'   If Not SASDAddVar(gSASc, lngSin, "CREATER_FLAG", mParam("CREATER_FLAG")) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "เลขที่ใบสั่งจ่ายน้ำมัน") Then
      GoTo BEFORE_EXIT
   End If
 
   mPetrolReqID = SASDGetValue(gSASc, lngSout, "PT_REQ_ID")
   mReqType = SASDGetValue(gSASc, lngSout, "REQ_TYPE")
   mDocNO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   mOrgId = SASDGetValue(gSASc, lngSout, "ORG_ID")
   mDocDate = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   mF103No = SASDGetValue(gSASc, lngSout, "F103_NO")
   mF103Date = UserDateToThai(SASDGetValue(gSASc, lngSout, "F103_DATE"))
   mFromOrg = SASDGetValue(gSASc, lngSout, "FROM_ORG")
   mToUser = SASDGetValue(gSASc, lngSout, "TO_USER")
   mRequestOrg = SASDGetValue(gSASc, lngSout, "REQUEST_ORG")
   mDohNo = SASDGetValue(gSASc, lngSout, "DOH_NO")
   mDOHCarNo = SASDGetValue(gSASc, lngSout, "DOH_CAR_NO")
   mLastMeter = SASDGetValue(gSASc, lngSout, "LAST_METER")
   mCurrentMeter = SASDGetValue(gSASc, lngSout, "CURRENT_METER")
   mRemark = SASDGetValue(gSASc, lngSout, "REMARK")
   mStatus = SASDGetValue(gSASc, lngSout, "STATUS")
   mRequestName = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
   mRequestPosition = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
   mApproveReqName = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_NAME")
   mApproveReqPosition = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_POSITION")
   strTmp = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_DATE")
   mApproveReqDate = SmartIIf(strTmp = "", "", ThaiDate(strTmp))
   mApprovePayName = SASDGetValue(gSASc, lngSout, "APPROVE_PAY_NAME")
   strTmp = SASDGetValue(gSASc, lngSout, "APPROVE_PAY_DATE")
   mApprovePayDate = SmartIIf(strTmp = "", "", ThaiDate(strTmp))
   strTmp = SASDGetValue(gSASc, lngSout, "PAY_DATE")
   mPayDate = SmartIIf(strTmp = "", "", ThaiDate(strTmp))
   mPayName = SASDGetValue(gSASc, lngSout, "PAY_NAME")
   mAccountName = SASDGetValue(gSASc, lngSout, "ACCOUNT_NAME")
   strTmp = SASDGetValue(gSASc, lngSout, "ACCOUNT_DATE")
   mAccountDate = SmartIIf(strTmp = "", "", ThaiDate(strTmp))
   mReceiveName = SASDGetValue(gSASc, lngSout, "RECEIVE_NAME")
   mReceivePosition = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   strTmp = SASDGetValue(gSASc, lngSout, "RECEIVE_DATE")
   mReceiveDate = SmartIIf(strTmp = "", "", ThaiDate(strTmp))
   mOrgCode = SASDGetValue(gSASc, lngSout, "ORG_CODE")
   mOrgName = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   mCreateUser = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   mCreateDatetime = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   mUpdateUser = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   mUpdateDatetime = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   
   ReDim pDataN(CONST_N_COL_COUNT) As String
   lngRecordCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   With cls
      
      If Not .init(gSASc, ColumnPipe, lngRecordCount, CONST_N_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_N_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_N_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_N_PREV_QUANTITY, "PREVIOUS_QUANTITY")
      Call .SetValue(CONST_N_PREV_DATE, "PREVIOUS_DATE")
      Call .SetValue(CONST_N_PETROL_QUANTITY, "PETROL_QUANTITY")
      Call .SetValue(CONST_N_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_N_PRICE, "PRICE")
      Call .SetValue(CONST_N_REQ_DESC, "REQ_DESC")
      
      For i = 1 To lngRecordCount
         
         pDataN(CONST_N_PART_CODE) = .GetValue(CONST_N_PART_CODE)
         pDataN(CONST_N_PART_NAME) = .GetValue(CONST_N_PART_NAME)
         pDataN(CONST_N_PREV_QUANTITY) = Format_Number(.GetValue(CONST_N_PREV_QUANTITY))
         pDataN(CONST_N_PREV_DATE) = UserDateToThai(.GetValue(CONST_N_PREV_DATE))
         pDataN(CONST_N_PETROL_QUANTITY) = Format_Number(.GetValue(CONST_N_PETROL_QUANTITY))
         pDataN(CONST_N_UNIT_SHORT_NAME) = .GetValue(CONST_N_UNIT_SHORT_NAME)
         pDataN(CONST_N_PRICE) = Format_Number(.GetValue(CONST_N_PRICE))
         pDataN(CONST_N_REQ_DESC) = .GetValue(CONST_N_REQ_DESC)
         
         If Not mCArrReportN.Add(pDataN) Then
            GoTo BEFORE_EXIT
         End If
      Next i
      
   End With
   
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
   Dim mLastY As Double
   Dim mStartYTableDetail As Double
   Dim mStartYFooter As Double
   Dim mTotalPrice As Double
   Dim dPrice As Double
   Dim textHeight As Double
   Dim RecordHeight As Double
   Dim mFlagFooterExceedPage As Boolean
   Dim mFlagFooterReachBottom As Boolean

   Operate = False
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   
   mFlagFooterExceedPage = False
   mFlagFooterReachBottom = False
   
   With mVSP
      .PaperSize = pprA4
      .Orientation = orPortrait
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      .StartDoc (True)
      
      mStartYTableDetail = .currentY
      
      .FontName = G_FONTNAMEDETAIL
      .fontSize = G_FONTSIZEDETAIL
      .fontBold = G_FONTBOLDDETAIL
      
      'Calculate Footer Height
      textHeight = 0
   
      strFormat = "<25|>12|^10|>!12|^!10|>!12|<19" & VSP_NEW_LINE
       strprint = "||||รวม| " & Format_Number(mTotalPrice) & "|" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)

       strprint = "||||||" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)
      
      strFormat = "^3|>12|^30|<5|^3|>12|^30|<5" & VSP_NEW_LINE
      strprint = "|เลขไมล์ครั้งก่อน|" & mLastMeter & "|กม.||เลขไมล์ปัจจุบัน|" & mCurrentMeter & "|กม." & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)

      strprint = "|||||" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)
      
      strFormat = "<10|^35|^!5|<10|^35|^5" & VSP_NEW_LINE
      strprint = "ผู้เบิก|||จ่ายเมื่อ| " & mPayDate & "|" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)
      
      If GetLenght(mRequestName) <> 0 Then
         strFormat = ">10|^35|<!5|>10|^35|^5" & VSP_NEW_LINE
         strprint = "|( " & mRequestName & " )||คลังพัสดุ||" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      Else
         strFormat = ">10|^35|<!5|>10|^35|^5" & VSP_NEW_LINE
         strprint = "(||)|คลังพัสดุ||" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      End If
      
      If GetLenght(mPayName) <> 0 Then
         strFormat = ">10|^35|^!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "ตำแหน่ง|" & mRequestPosition & "|||( " & mPayName & " )|" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      Else
         strFormat = ">10|^35|^!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "ตำแหน่ง|" & mRequestPosition & "||(||)" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      End If
      
      strFormat = "<10|^35|^!5|<12|^33|^5" & VSP_NEW_LINE
      strprint = "ผู้อนุมัติให้เบิก|||ลงบัญชีพัสดุเมื่อ| " & mAccountDate & "|" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)
      
      If GetLenght(mApproveReqName) <> 0 Then
         strFormat = ">10|^35|<!5|>10|^35|^5" & VSP_NEW_LINE
         strprint = "|( " & mApproveReqName & " )||บัญชีพัสดุ||" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      Else
         strFormat = ">10|^35|<!5|>10|^35|^5" & VSP_NEW_LINE
         strprint = "(||)|บัญชีพัสดุ||" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      End If
      
      If GetLenght(mAccountName) <> 0 Then
         strFormat = ">10|^35|^!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "ตำแหน่ง|" & mApproveReqPosition & "|||( " & mAccountName & " )|" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      Else
         strFormat = ">10|^35|^!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "ตำแหน่ง|" & mApproveReqPosition & "||(||)" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      End If
      
      strFormat = ">10|^35|^!5|^50" & VSP_NEW_LINE
      strprint = "|" & mApproveReqDate & "||" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)
      
      strFormat = "<10|^35|^!5|<10|^35|^5" & VSP_NEW_LINE
      strprint = "จ่ายได้|||รับของเมื่อ| " & mReceiveDate & "|" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)
      
      strFormat = ">10|^35|^!5|>10|^35|^5" & VSP_NEW_LINE
      strprint = "หัวหน้าพัสดุ|||ผู้รับของ||" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)
      
      If GetLenght(mApprovePayName) <> 0 And GetLenght(mReceiveName) <> 0 Then
         strFormat = ">10|^35|<!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "|( " & mApprovePayName & " )|||( " & mReceiveName & " )|" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      ElseIf GetLenght(mApprovePayName) <> 0 And GetLenght(mReceiveName) = 0 Then
         strFormat = ">10|^35|<!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "|( " & mApprovePayName & " )||(||)" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      ElseIf GetLenght(mApprovePayName) = 0 And GetLenght(mReceiveName) <> 0 Then
         strFormat = ">10|^35|<!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "(||)||( " & mReceiveName & " )|" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      Else
         strFormat = ">10|^35|<!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "(||)|(||)" & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, textHeight)
      End If
      
      strprint = "|" & mApprovePayDate & "||ตำแหน่ง| " & mReceivePosition & "|" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, textHeight)
      
      
      'End Calculate Footer Height
      
      mTotalPrice = 0
       For i = 1 To mCArrReportN.ItemCount
         dPrice = CDbl(UnFormat_Number(mCArrReportN(i, CONST_N_PRICE))) 'CDbl(UnFormat_Number(mCArrReportN(i, CONST_N_PETROL_QUANTITY))) * CDbl(UnFormat_Number(mCArrReportN(i, CONST_N_PRICE)))
         strFormat = "<!25|>!12|^!10|>!12|<!10|>!12|<!19" & VSP_NEW_LINE
         strprint = mCArrReportN(i, CONST_N_PART_NAME) & " (" & mCArrReportN(i, CONST_N_PART_CODE) & ")" & _
                           "|" & mCArrReportN(i, CONST_N_PREV_QUANTITY) & _
                           "|" & mCArrReportN(i, CONST_N_PREV_DATE) & _
                           "|" & mCArrReportN(i, CONST_N_PETROL_QUANTITY) & _
                           "|" & mCArrReportN(i, CONST_N_UNIT_SHORT_NAME) & _
                           "|" & Format_Number(CStr(dPrice)) & _
                           "|" & mCArrReportN(i, CONST_N_REQ_DESC) & _
                           "" & VSP_NEW_LINE
         'Calculate Record Height
         RecordHeight = 0
         Call CalculateTable(strFormat, strprint, RecordHeight)
         'End Calculate Record Height
         If .currentY + textHeight + RecordHeight > .PageHeight - .MarginBottom And i + 1 > mCArrReportN.ItemCount Then
            mFlagFooterExceedPage = True
            Call .DrawLine(.MarginLeft, mStartYTableDetail, .MarginLeft, .currentY)
            Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 7)  'Bottom Line of Table Detail
            .NewPage
         End If
         Call .AddTable_MAdj(strFormat, strprint, mCol, "0.9|0|0|0|0|0|0.9")
         mTotalPrice = mTotalPrice + dPrice
         If mFlagFooterExceedPage Then
            Do While (mFlagFooterReachBottom = False)
               'Calculate Empty Record Height
               RecordHeight = 0
               strprint = "||||||" & VSP_NEW_LINE
               Call CalculateTable(strFormat, strprint, RecordHeight)
               If .currentY + textHeight + (RecordHeight * 2) > .PageHeight - .MarginBottom Then
                  mFlagFooterReachBottom = True
               Else
                  Call .AddTable_MAdj(strFormat, strprint, mCol, "0.9|0|0|0|0|0|0.9")
               End If
               'End Calculate Empty Record Height
            Loop
         End If
      Next i
      
      RecordHeight = 0
      strFormat = "<!25|>!12|^!10|>!12|<!10|>!12|<!19" & VSP_NEW_LINE
      strprint = "||||||" & VSP_NEW_LINE
      Call CalculateTable(strFormat, strprint, RecordHeight)
      Do While (.currentY + textHeight + (RecordHeight * 2) < .PageHeight - .MarginBottom)
         Call .AddTable(strFormat, "", strprint, mCol)
      Loop
       
       Call .DrawLine(.MarginLeft, mStartYTableDetail, .MarginLeft, .currentY)
       Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 7)    'Bottom Line of Table Detail
       
       strFormat = "<25|>12|^10|>!12|^!10|>!12|<19" & VSP_NEW_LINE
       strprint = "||||รวม| " & Format_Number(mTotalPrice) & "|" & VSP_NEW_LINE
       Call .AddTable(strFormat, "", strprint, mCol)
       Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 5, 6)    'Bottom Line of Table Detail TotalPrice
      
      .FreeLine
      
      strFormat = "^3|>12|^30|<5|^3|>12|^30|<5" & VSP_NEW_LINE
      strprint = "|เลขไมล์ครั้งก่อน|" & mLastMeter & "|กม.||เลขไมล์ปัจจุบัน|" & mCurrentMeter & "|กม." & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)

      .FreeLine
      mStartYFooter = .currentY
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      
      strFormat = "<10|^35|^!5|<10|^35|^5" & VSP_NEW_LINE
      strprint = "ผู้เบิก|||จ่ายเมื่อ| " & mPayDate & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      If GetLenght(mRequestName) <> 0 Then
         strFormat = ">10|^35|<!5|>10|^35|^5" & VSP_NEW_LINE
         strprint = "|( " & mRequestName & " )||คลังพัสดุ||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      Else
         strFormat = ">10|^35|<!5|>10|^35|^5" & VSP_NEW_LINE
         strprint = "(||)|คลังพัสดุ||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      End If
      
      If GetLenght(mPayName) <> 0 Then
         strFormat = ">10|^35|^!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "ตำแหน่ง|" & mRequestPosition & "|||( " & mPayName & " )|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      Else
         strFormat = ">10|^35|^!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "ตำแหน่ง|" & mRequestPosition & "||(||)" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      End If
      
      .penStyle = psDot
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      .penStyle = psSolid
      
      strFormat = "<10|^35|^!5|<12|^33|^5" & VSP_NEW_LINE
      strprint = "ผู้อนุมัติให้เบิก|||ลงบัญชีพัสดุเมื่อ| " & mAccountDate & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      If GetLenght(mApproveReqName) <> 0 Then
         strFormat = ">10|^35|<!5|>10|^35|^5" & VSP_NEW_LINE
         strprint = "|( " & mApproveReqName & " )||บัญชีพัสดุ||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      Else
         strFormat = ">10|^35|<!5|>10|^35|^5" & VSP_NEW_LINE
         strprint = "(||)|บัญชีพัสดุ||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      End If
      
      If GetLenght(mAccountName) <> 0 Then
         strFormat = ">10|^35|^!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "ตำแหน่ง|" & mApproveReqPosition & "|||( " & mAccountName & " )|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      Else
         strFormat = ">10|^35|^!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "ตำแหน่ง|" & mApproveReqPosition & "||(||)" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      End If
      
      strFormat = ">10|^35|^!5|^50" & VSP_NEW_LINE
      strprint = "|" & mApproveReqDate & "||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      .penStyle = psDot
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      .penStyle = psSolid
      
      strFormat = "<10|^35|^!5|<10|^35|^5" & VSP_NEW_LINE
      strprint = "จ่ายได้|||รับของเมื่อ| " & mReceiveDate & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      strFormat = ">10|^35|^!5|>10|^35|^5" & VSP_NEW_LINE
      strprint = "หัวหน้าพัสดุ|||ผู้รับของ||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      If GetLenght(mApprovePayName) <> 0 And GetLenght(mReceiveName) <> 0 Then
         strFormat = ">10|^35|<!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "|( " & mApprovePayName & " )|||( " & mReceiveName & " )|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      ElseIf GetLenght(mApprovePayName) <> 0 And GetLenght(mReceiveName) = 0 Then
         strFormat = ">10|^35|<!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "|( " & mApprovePayName & " )||(||)" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      ElseIf GetLenght(mApprovePayName) = 0 And GetLenght(mReceiveName) <> 0 Then
         strFormat = ">10|^35|<!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "(||)||( " & mReceiveName & " )|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      Else
         strFormat = ">10|^35|<!5|>10|^35|<5" & VSP_NEW_LINE
         strprint = "(||)|(||)" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      End If
      
      strprint = "|" & mApprovePayDate & "||ตำแหน่ง| " & mReceivePosition & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      Call .DrawLine(.MarginLeft, mStartYFooter, .MarginLeft, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, mStartYFooter, .PageWidth - .MarginRight, .currentY)
      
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
   Dim mLastY As Double
   Dim mStartYTableHeader As Double

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
   
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .fontSize = G_FONTSIZEHEADER
      .fontBold = G_FONTBOLDHEADER
      
      mStartYTableHeader = .currentY
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)  'Top Line of TableHeader
      
      strFormat = "^!25|^!22|^!12|^!10|^!12|^!19" & VSP_NEW_LINE
      strprint = "|เบิกครั้งสุดท้าย||||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2)
      
      mLastY = .currentY
      .currentY = .currentY - 150
      strprint = "รายการ||จำนวนเบิกครั้งนี้|หน่วย|ราคา|ใช้งาน" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      .currentY = mLastY
      
      strFormat = "^!25|^!12|^!10|^!12|^!10|^!12|^!19" & VSP_NEW_LINE
      strprint = "|จำนวน|วันที่||||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'Bottom Line of TableHeader
      Call .DrawLine(.MarginLeft, mStartYTableHeader, .MarginLeft, .currentY)      'Left Line of TableHeader
      
   End With
   
   
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   Dim strprint As String
   Dim strFormat As String
   Dim mLastY As Double

   If Not mblnNewPage Then GoTo BEFORE_EXIT
      
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .fontSize = G_FONTSIZEHEADER
      .fontBold = G_FONTBOLDHEADER
      
      mLastY = .currentY
      strFormat = "<20|^60|>20" & VSP_NEW_LINE
      strprint = mBudgetEquipTypeDesc & "||พ. 1-03" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      .FontName = G_FONTNAMETOP
      .fontSize = G_FONTSIZETOP
      .fontBold = G_FONTBOLDTOP
      
      .currentY = mLastY
      strprint = "|ใบสั่งจ่ายน้ำมัน (จากคลังพัสดุ)|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      .FontName = G_FONTNAMEHEADER
      .fontSize = G_FONTSIZEHEADER
      .fontBold = G_FONTBOLDHEADER
      
      strprint = "||กรมทางหลวง" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      mLastY = .currentY
      strprint = "||เริ่มใช้ 19 ธ.ค. 2545" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      .currentY = mLastY
      
      .FontName = G_FONTNAMEHEADER
      .fontSize = G_FONTSIZEHEADER
      .fontBold = G_FONTBOLDHEADER
      
      strFormat = "<15|<60|^25" & VSP_NEW_LINE
      strprint = "ศูนย์เครื่องจักรกล|" & mOrgCode & " " & mOrgName & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      strprint = "เลขที่ขอเบิก|" & mDocNO & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      mLastY = .currentY
      
      strFormat = "<10|<50|<10|<30" & VSP_NEW_LINE
      strprint = "จาก|" & mFromOrg & "|เลขที่|" & mF103No & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      strprint = "ถึง|" & mToUser & "|วันที่|" & mF103Date & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      strprint = "||หน่วยงาน|" & mRequestOrg & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      strFormat = "<40|<60" & VSP_NEW_LINE
      strprint = "ขอเบิกใช้กับยานพาหนะ/เครื่องจักรหมายเลขกรม|" & IIf(mDohNo <> "", Format_Machine(mDohNo), "") & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      .FreeLine
      
      Call PrintHeader
      
      .FontName = G_FONTNAMEDETAIL
      .fontSize = G_FONTSIZEDETAIL
      .fontBold = G_FONTBOLDDETAIL
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub

Private Sub CalculateTable(ByVal strFormat As String, ByVal strprint As String, ByRef textHeight As Double)
On Error GoTo ErrHandle
   
   With mVSP
   
      .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strprint

      textHeight = textHeight + .TextHei
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTable")
   err.Raise gErrhandler.LastErrNo, "CalculateTable", gErrhandler.LastErrMsg
End Sub
