VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF308"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF308"
Private Const REPORT_NAME As String = "ใบส่งของ"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mCArrReportN As CGrdArray
Private mCol() As Long
Private mStartYofPageNo As Double

Private Const MAX_N = 10

Private mStartYofHeaderN As Double 'Y position begin of header
Private mStartYofHeaderPetrol As Double 'Y position begin of header
Private mblPrintLeftLineN As Boolean

'/* Varable for service E3_GetReturn*/
Private Const CONST_COL_COUNT = 4
Private Const CONST_QUANTITY = 0
Private Const CONST_UNIT_SHORT_NAME = 1
Private Const CONST_FILL_IN = 2
Private Const CONST_PART_NAME = 3

Private Const CONST_FIX_HEIGHT = 4100
Private Const CONST_ROW_HEIGHT = 376.8

Private mDocNO As String
Private mDocDate As String
Private mFromSection As String
Private mToSection As String
Private mRemark As String
Private mSendBy As String
Private mSendDate As String
Private mSendName As String
Private mSendPosition As String
Private mSignSendDate As String
Private mReceiveName As String
Private mReceivePosition As String
Private mSignReceiveDate As String
Private mOrgDesc As String
Private mPartReqID As String
Private mF104No As String
Private mRepairReqID As String
Private mF601No As String
Private mReturnType As String


Private Sub Class_Initialize()
On Error GoTo ErrHandle

   mblnPrintHeader = True
   mblnNewPage = True
   
   Set mCArrReportN = New CGrdArray
   mCArrReportN.Init (CONST_COL_COUNT)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportN = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
End Property

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   Set mVSP = RHS
End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
   
   Call mParam.Add(Item, Key)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

   Call ClearParam

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
End Function

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   clsReport_Previews = Previews(ErrCode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   clsReport_Prints = Prints(ErrCode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Private Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   Previews = Operate(True, ErrCode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   
   Prints = Operate(False, ErrCode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(ErrCode) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmpRecord As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim strOrgName As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   
   GetData = False
   
   strServiceName = "E7_GetReturn"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mParam("PART_RETURN_ID")) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   mDocDate = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   mFromSection = SASDGetValue(gSASc, lngSout, "FROM_SECTION")
   mToSection = SASDGetValue(gSASc, lngSout, "TO_SECTION")
   mRemark = SASDGetValue(gSASc, lngSout, "REMARK")
   mSendBy = SASDGetValue(gSASc, lngSout, "SEND_BY")
   If SASDGetValue(gSASc, lngSout, "SEND_DATE") <> "" Then
      mSendDate = UserDateToThai(SASDGetValue(gSASc, lngSout, "SEND_DATE"))
   End If
   mSendName = SASDGetValue(gSASc, lngSout, "SEND_NAME")
   mSendPosition = SASDGetValue(gSASc, lngSout, "SEND_POSITION")
   If SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE") <> "" Then
      mSignSendDate = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE"))
   End If
   mReceiveName = SASDGetValue(gSASc, lngSout, "RECEIVE_NAME")
   mReceivePosition = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   If SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE") <> "" Then
      mSignReceiveDate = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE"))
   End If
   
   strOrgCode = SASDGetValue(gSASc, lngSout, "ORG_CODE")
   strOrgSubCode = SASDGetValue(gSASc, lngSout, "ORG_SUBCODE")
   strOrgName = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   mOrgDesc = strOrgCode & "-" & strOrgSubCode & " : " & strOrgName
   
   mReturnType = SASDGetValue(gSASc, lngSout, "RETURN_TYPE")
   
   'Data Detail
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean

   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i

   aString(CONST_QUANTITY) = SASDGetValue(gSASc, lngSout, "QUANTITY")
   aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(CONST_FILL_IN) = SASDGetValue(gSASc, lngSout, "FILL_IN")
   aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")

   mCArrReportN.Clear

   For i = 0 To lngRowCount - 1

      pData(CONST_QUANTITY) = GetParam(aString(CONST_QUANTITY), aStart(CONST_QUANTITY), aEof(CONST_QUANTITY))
      pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
      pData(CONST_FILL_IN) = GetParam(aString(CONST_FILL_IN), aStart(CONST_FILL_IN), aEof(CONST_FILL_IN))
      pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))

      If Not mCArrReportN.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i
   
   'Relate Detail [PART_REQ]
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT_1"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT_1"))
   
   mPartReqID = ""
   mF104No = ""
   
   If lngRowCount > 0 Then
      ReDim aStart(lngRowCount - 1) As Long
      ReDim aEof(lngRowCount - 1) As Boolean
      
      For i = 0 To lngRowCount - 1
         aStart(i) = 1
      Next i
      
      For i = 0 To lngRowCount - 1
         
         strTmpRecord = SASDGetValue_Array(gSASc, lngSout, "RECORD_1", i)
         
         For j = 0 To lngColCount - 1
         
            Select Case j
               Case 0
                  If i > 0 Then
                     mPartReqID = mPartReqID & ", "
                  End If
                  mPartReqID = mPartReqID & GetParam(strTmpRecord, aStart(i), aEof(i))
               
               Case 1
                  If i > 0 Then
                     mF104No = mF104No & ", "
                  End If
                  mF104No = mF104No & GetParam(strTmpRecord, aStart(i), aEof(i))
               
               Case 2
'                   = UserDateToThai(GetParam(strTmpRecord, aStart(i), aEof(i)))
               
            End Select
         Next j
      Next i

   End If
   
   'Relate Detail [REPAIR_REQ]
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT_2"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT_2"))
   
   mRepairReqID = ""
   mF601No = ""
   
   If lngRowCount > 0 Then
      ReDim aStart(lngRowCount - 1) As Long
      ReDim aEof(lngRowCount - 1) As Boolean
      
      For i = 0 To lngRowCount - 1
         aStart(i) = 1
      Next i
      
      For i = 0 To lngRowCount - 1
         
         strTmpRecord = SASDGetValue_Array(gSASc, lngSout, "RECORD_2", i)
         
         For j = 0 To lngColCount - 1
         
            Select Case j
               Case 0
                  If i > 0 Then
                     mRepairReqID = mRepairReqID & ", "
                  End If
                  mRepairReqID = mRepairReqID & GetParam(strTmpRecord, aStart(i), aEof(i))
               
               Case 1
                  If i > 0 Then
                     mF601No = mF601No & ", "
                  End If
                  mF601No = mF601No & GetParam(strTmpRecord, aStart(i), aEof(i))
               
               Case 2
'                   = UserDateToThai(GetParam(strTmpRecord, aStart(i), aEof(i)))
               
            End Select
         Next j
      Next i

   End If

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(blnPreview As Boolean, ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   Dim strFormat As String
   Dim strPrint As String
   Dim i As Long
   Dim startYVerticalLine As Double
   Dim LastY As Double
   Dim page As Integer
   
   Dim mQuantity As String
   Dim mUnitName As String
   Dim mFillin As String
   Dim mPartName As String

   Operate = False
   
   If Not GetData(ErrCode) Then GoTo BEFORE_EXIT
   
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
   
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      strFormat = "^!20|<!15|<!65" & VSP_NEW_LINE
      
      'Table Details
      startYVerticalLine = .currentY
      For i = 1 To mCArrReportN.ItemCount
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         
         mQuantity = mCArrReportN.data(i, CONST_QUANTITY)
         mUnitName = mCArrReportN.data(i, CONST_UNIT_SHORT_NAME)
         mFillin = mCArrReportN.data(i, CONST_FILL_IN)
         mPartName = mCArrReportN.data(i, CONST_PART_NAME)
         
         strPrint = mFillin & "|" & Space$(2) & mQuantity & Space$(2) & mUnitName & "|" & mPartName & "" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         strPrint = ""
         If i + 2 = mCArrReportN.ItemCount Then
            '1 of 2 Last Record of Table
            mQuantity = mCArrReportN.data(i + 1, CONST_QUANTITY)
            mUnitName = mCArrReportN.data(i + 1, CONST_UNIT_SHORT_NAME)
            mFillin = mCArrReportN.data(i + 1, CONST_FILL_IN)
            mPartName = mCArrReportN.data(i + 1, CONST_PART_NAME)
            strPrint = mFillin & "|" & Space$(2) & mQuantity & Space$(2) & mUnitName & "|" & mPartName & "" & VSP_NEW_LINE
            'Calc Height After Add 1 of 2 Last Record
            .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strPrint
            
            If (.currentY + CONST_FIX_HEIGHT + .TextHei) > .PageHeight - .MarginBottom Then
               Call .DrawLine(.MarginLeft, startYVerticalLine, .MarginLeft, .currentY)
               .NewPage
            End If
         ElseIf .currentY > .PageHeight - .MarginBottom Then
            Call .DrawLine(.MarginLeft, startYVerticalLine, .MarginLeft, .currentY)
            .NewPage
         Else
            Call .DrawLine(.MarginLeft, startYVerticalLine, .MarginLeft, .currentY)
         End If
         
      Next i
      
      'เติมช่องว่างให้เต็มหน้า  ในหน้าสุดท้าย
      strPrint = "||" & VSP_NEW_LINE
      startYVerticalLine = .currentY
      Do While (.currentY + (CONST_ROW_HEIGHT * 2) < .PageHeight - .MarginBottom - CONST_FIX_HEIGHT)
         Call .AddTable(strFormat, "", strPrint, mCol)
      Loop
      
      ' เส้นปิดท้ายตาราง
      Call .DrawLine(.MarginLeft, startYVerticalLine, .MarginLeft, .currentY)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 3)
      'ส่วนของผู้ลงนาม
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      strFormat = "<100|^0" & VSP_NEW_LINE
      If mReturnType <> "C" Then
         strPrint = "ตามใบเบิกเลขที่ " & mF104No & "|" & VSP_NEW_LINE
      Else
         strPrint = "ตามใบรายงานขอซ่อมเลขที่ " & mF601No & "|" & VSP_NEW_LINE
      End If
      
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .FreeLine
      
      strFormat = "<10|<40|^10|<40" & VSP_NEW_LINE
      strPrint = Space$(2) & "ส่งไปโดย|" & Space$(2) & mSendBy & "|วันที่|" & Space$(2) & mSendDate & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "^100|^0" & VSP_NEW_LINE
      strPrint = "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = ">30|<15|^10|^35|>10" & VSP_NEW_LINE
      strPrint = "(ลงวันที่)|" & Space$(2) & mSignSendDate & "|(ลงนาม)||ผู้จัดส่ง" & Space$(2) & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      If Len(mSendName) <> 0 Then
         strFormat = "<10|^35|>10|^35|<10" & VSP_NEW_LINE
         strPrint = "|||( " & mSendName & " )|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
      Else
         strFormat = "<10|^35|>10|^35|<10" & VSP_NEW_LINE
         strPrint = "||(||)" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
      End If
      
      strFormat = "^100|^0" & VSP_NEW_LINE
      strPrint = "ข้าพเจ้าขอรับรองว่าสิ่งของที่มีนามข้างบนนี้  ได้รับถูกต้องแล้ว|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "^100|^0" & VSP_NEW_LINE
      strPrint = "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = ">30|<15|^10|^45" & VSP_NEW_LINE
      strPrint = "(วันที่)|" & Space$(2) & mSignReceiveDate & "|(ลงนาม)|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      If Len(mReceiveName) <> 0 Then
         strFormat = "<10|^35|>10|^35|<10" & VSP_NEW_LINE
         strPrint = "|||( " & mReceiveName & " )|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
      Else
         strFormat = "<10|^35|>10|^35|<10" & VSP_NEW_LINE
         strPrint = "||(||)" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
      End If
      
      strFormat = "<10|^35|>10|^35|<10" & VSP_NEW_LINE
      strPrint = "||ตำแหน่ง|" & mReceivePosition & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .EndDoc
      
      For page = 1 To .PageCount
         .StartOverlay page
         .currentY = mStartYofPageNo
         .currentX = (10.54 * 1027) '(10.45 * 1440)
         .FontName = G_FONTNAMEPAGEDATE
         .FontSize = G_FONTSIZEPAGEDATE_S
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
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub ClearParam()
On Error GoTo ErrHandle

   Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
   Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

   Dim strFormat As String
   Dim strPrint As String
   Dim StartVerticalLineY As Double
   Dim LastY As Double

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
   
   With mVSP
      StartVerticalLineY = .currentY
      
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      strFormat = "^!20|^!15|^!65" & VSP_NEW_LINE
      strPrint = "บรรจุใน|จำนวนสิ่งของ|รายชื่อสิ่งของ" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)

      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of header
      
      Call .DrawLine(.MarginLeft, StartVerticalLineY, .MarginLeft, .currentY) 'left line of header
      
      'reset FONT DETAIL  in case of auto-newpage
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
   End With
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   Dim strFormat As String
   Dim strPrint As String
   Dim LastY As Double
   Dim BeginY4VerticalLine As Double

   If Not mblnNewPage Then GoTo BEFORE_EXIT

   With mVSP
      .currentY = .MarginTop + 300
      
      mStartYofHeaderN = .currentY
      BeginY4VerticalLine = .currentY
      
      LastY = .currentY
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      strFormat = "<85|>15" & VSP_NEW_LINE
      strPrint = "|พ. 1-19" & Space$(2) & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .currentY = LastY
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      strFormat = "^100|" & VSP_NEW_LINE
      strPrint = "" & REPORT_NAME & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .currentY = LastY
      strFormat = "^100|^0" & VSP_NEW_LINE
      strPrint = "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      mStartYofPageNo = .currentY
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE_S
      .FontBold = G_FONTBOLDPAGEDATE
      strFormat = "<85|>15" & VSP_NEW_LINE
      strPrint = "|หน้าที่" & Space$(1) & mVSP.CurrentPage & Space$(1) & "/" & Space$(7) & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      strFormat = "<30|^40|>10|<20" & VSP_NEW_LINE
      strPrint = Space$(2) & "กรมทางหลวง||เลขที่|" & Space$(2) & mDocNO & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      strFormat = "<16|<54|>10|<20" & VSP_NEW_LINE
      strPrint = Space$(2) & "ศูนย์เครื่องจักรกล| " & Space$(2) & mOrgDesc & " |ลงวันที่|" & Space$(2) & mDocDate & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .currentY = .currentY + 100
      strFormat = "<5|<45|>5|<45" & VSP_NEW_LINE
      strPrint = Space$(2) & "จาก| " & Space$(2) & mFromSection & " |ถึง|" & Space$(2) & mToSection & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      strFormat = "<10|<90" & VSP_NEW_LINE
      strPrint = Space$(2) & "หมายเหตุ|" & Space$(2) & mRemark & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .FreeLine
      
      Call PrintHeader
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub

