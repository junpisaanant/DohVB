VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF202"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "ใบแจ้งหนี้ค่าเช่า"
Private Const SCREEN_ID = "ACCF202"
Private Const C_ORIENTATION = orPortrait

Private Enum COL
   C_SEND_RENT_ID
   C_ORG_FULLNAME
   C_ORG_ADDR_NO
   C_ORG_ADDR_MOO
   C_ORG_ADDR_BUILDING
   C_ORG_ADDR_ROAD
   C_ORG_ADDR_TUMBON
   C_ORG_ADDR_AMPHUR
   C_ORG_ADDR_POSTCODE
   C_ORG_PRV_NAME
   C_ORG_PRV_CODE
   C_ORG_TEL
   C_ORG_FAX
   C_ORG_TAX_ID
   C_INV_DOC_NO
   C_INV_DOC_DATE
   C_RENTER_FULLNAME
   C_RENTER_ADDR
   C_RENTER_TEL
   C_RENTER_FAX
   C_W_SEQ_NO
   C_V_SEQ_NO
   C_C_SEQ_NO
   C_O_SEQ_NO
   C_S_SEQ_NO
   C_W_AMT
   C_V_AMT
   C_C_AMT
   C_O_AMT
   C_S_AMT
   C_VAT_AMT
   C_EXAMINER_NAME
   C_EXAMINER_POS
   C_SIGNATORY_NAME
   C_SIGNATORY_POS1
   C_SIGNATORY_POS2
   C_SIGNATORY_POS3
   C_REC_NAME
   C_REC_POS
   C_RENTER_ID
   C_BUDGET_YEAR
   C_RENT_ORG_ID
   REF_DOC_NO
   C_ORG_FULL_ADDR
   C_ORG_SHORT_ADDR
   C_TOTAL_AMT
   C_RENT_MONTH_NAME
   count
End Enum


Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private mData As CgrdArray


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private MODULE_NAME As String

Private mStartY As Double
Dim strPrint As String
Dim strFormat As String
Dim pcol() As Long

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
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

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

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

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      
      'Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub OnMvspNewPage()
On Error GoTo ErrHandle
 Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   With mvsp
      
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
            
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP
      
      
      
      HEAD_FORMAT = ">1|^98|<1;"
      .FontSize = 20
      mStartY = .currentY
'      Call .AddTable(HEAD_FORMAT, "", "|" & TITLE_NAME & "|", pcol())
'
'      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, .currentY, 1600, 1900)
'
'
'      .FontSize = 12
'      Call .AddTable(">100|", "", "กรมทางหลวง|", pcol())
'      Call .AddTable(">100|", "", "ง. 2 - 44|", pcol())
'
'      Call .FreeLine
'      Call .FreeLine
'      Call .FreeLine
'      Call .FreeLine
'
'      .FontSize = 20
'      Call .AddTable(HEAD_FORMAT, "", "|ใบเสร็จรับเงิน|", pcol())
'
'      .FontSize = 12
'      Call .AddTable(">80|^20;", "", "เลขที่|" & mF2096Data.rcpNo, pcol())
'      Call DrawDotLine(mvsp, ">80|^20;", 2, 2)
'      Call .AddTable(">80|^20;", "", "เลขประจำตัวผู้เสียภาษี|" & mF2096Data.orgTaxId, pcol())
'      Call DrawDotLine(mvsp, ">80|^20;", 2, 2)
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnMvspNewPage")
   err.Raise gErrhandler.LastErrNo, "OnMvspNewPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Call OnMvspNewPage
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pcol() As Long
Dim sAddr As OrgAddressType
Dim RowCount As Long
Dim rowcount2 As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim cls3 As clsPipeData
Dim i As Long
Dim j As Long
Dim pData() As String
Dim sTmp As String
   GetData = False
   
   Set mData = New CgrdArray
   Call mData.Init(COL.count)
   
   pSASD = mParam("PSASD")
   
   If Not CallService(gSaSc, "A2_RepACCF201_2", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   
   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
      Call cls.SetValue(i, "RECORD")
      
      pData(COL.C_SEND_RENT_ID) = cls.GetValue(i)
      pData(COL.C_ORG_FULLNAME) = cls.GetValue(i)
      pData(COL.C_ORG_ADDR_NO) = cls.GetValue(i)
      pData(COL.C_ORG_ADDR_MOO) = cls.GetValue(i)
      pData(COL.C_ORG_ADDR_BUILDING) = cls.GetValue(i)
      pData(COL.C_ORG_ADDR_ROAD) = cls.GetValue(i)
      pData(COL.C_ORG_ADDR_TUMBON) = cls.GetValue(i)
      pData(COL.C_ORG_ADDR_AMPHUR) = cls.GetValue(i)
      pData(COL.C_ORG_ADDR_POSTCODE) = cls.GetValue(i)
      pData(COL.C_ORG_PRV_NAME) = cls.GetValue(i)
      pData(COL.C_ORG_PRV_CODE) = cls.GetValue(i)
      pData(COL.C_ORG_TEL) = cls.GetValue(i)
      pData(COL.C_ORG_FAX) = cls.GetValue(i)
      pData(COL.C_ORG_TAX_ID) = cls.GetValue(i)
      pData(COL.C_INV_DOC_NO) = cls.GetValue(i)
      pData(COL.C_INV_DOC_DATE) = cls.GetValue(i)
      pData(COL.C_RENTER_FULLNAME) = cls.GetValue(i)
      pData(COL.C_RENTER_ADDR) = cls.GetValue(i)
      pData(COL.C_RENTER_TEL) = cls.GetValue(i)
      pData(COL.C_RENTER_FAX) = cls.GetValue(i)
      pData(COL.C_W_SEQ_NO) = cls.GetValue(i)
      pData(COL.C_V_SEQ_NO) = cls.GetValue(i)
      pData(COL.C_C_SEQ_NO) = cls.GetValue(i)
      pData(COL.C_O_SEQ_NO) = cls.GetValue(i)
      pData(COL.C_S_SEQ_NO) = cls.GetValue(i)
      pData(COL.C_W_AMT) = cls.GetValue(i)
      pData(COL.C_V_AMT) = cls.GetValue(i)
      pData(COL.C_C_AMT) = cls.GetValue(i)
      pData(COL.C_O_AMT) = cls.GetValue(i)
      pData(COL.C_S_AMT) = cls.GetValue(i)
      pData(COL.C_VAT_AMT) = cls.GetValue(i)
      pData(COL.C_EXAMINER_NAME) = cls.GetValue(i)
      pData(COL.C_EXAMINER_POS) = cls.GetValue(i)
      pData(COL.C_SIGNATORY_NAME) = cls.GetValue(i)
      pData(COL.C_SIGNATORY_POS1) = cls.GetValue(i)
      pData(COL.C_SIGNATORY_POS2) = cls.GetValue(i)
      pData(COL.C_SIGNATORY_POS3) = cls.GetValue(i)
      pData(COL.C_REC_NAME) = cls.GetValue(i)
      pData(COL.C_REC_POS) = cls.GetValue(i)
      pData(COL.C_RENTER_ID) = cls.GetValue(i)
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(i)
      pData(COL.C_RENT_ORG_ID) = cls.GetValue(i)
      pData(COL.C_RENT_MONTH_NAME) = cls.GetValue(i)
      pData(COL.REF_DOC_NO) = gSaSc.SASDGetValue(rcode, "REF_DOC_NO[" & i & "]")

      With sAddr
         .addrAmphur = pData(COL.C_ORG_ADDR_AMPHUR)
         .addrBuilding = pData(COL.C_ORG_ADDR_BUILDING)
         .addrMoo = pData(COL.C_ORG_ADDR_MOO)
         .addrNo = pData(COL.C_ORG_ADDR_NO)
         .addrPostCode = pData(COL.C_ORG_ADDR_POSTCODE)
         .addrPrvCode = pData(COL.C_ORG_PRV_CODE)
         .addrPrvName = pData(COL.C_ORG_PRV_NAME)
         .addrRoad = pData(COL.C_ORG_ADDR_ROAD)
         .addrTumbon = pData(COL.C_ORG_ADDR_TUMBON)
      End With

      pData(COL.C_ORG_FULL_ADDR) = Format_Address(sAddr, full_addr)
      pData(COL.C_ORG_SHORT_ADDR) = Format_Address(sAddr, short_addr)
      
      pData(COL.C_TOTAL_AMT) = CStr(StrToDbl(pData(COL.C_W_AMT)) + _
                                          StrToDbl(pData(COL.C_V_AMT)) + StrToDbl(pData(COL.C_C_AMT)) + _
                                          StrToDbl(pData(COL.C_O_AMT)) + StrToDbl(pData(COL.C_S_AMT)))
      
      mData.Add pData

   Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim strFormat As String
Dim pData() As String
Dim row As Long
Dim i As Long
   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "<50|^10|>18|^4|>18;"
      COLUMN_FORMAT = "<50|^10|^20|^20;"
      
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      If Not GetData(errcode) Then Exit Function
      
      .StartDoc (True)
         
         For i = 1 To mData.ItemCount
            
            If i > 1 Then Call .NewPage
            'Call PrintFaceSheet(i)
            'Call .NewPage
            Call PrintDetail(i)
                        
         Next i
         
      .EndDoc
            
      End With
      
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

'#########################'
'*******   PRINT EF15  **********
'#########################'

Private Sub PrintDetail(Index As Long)
On Error GoTo ErrHandle

   Dim defaultSpace As String
   Dim dblTmpY As Double
   
   With mvsp
      defaultSpace = Space$(5)
      .TableBorder = tbNone
      .FontSize = 16
      
      .FontBold = True
      strFormat = "^!87|^!13;"
      strPrint = "|แบบ EF15;"
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 2, 2)
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 2, 2)
      .FontBold = False
      
      .FontSize = 20
      strFormat = "^100|;"
      strPrint = EF_HEADER & "|;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(18, tcFontSize, 1, 1)
      .EndTable
      .FontSize = 18
      
      strFormat = "^100|;"
      strPrint = TITLE_NAME & "|;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(16, tcFontSize, 1, 1)
      .EndTable
      Call .FreeLine
      .FontSize = 14
      
      strFormat = "<9|<46|<20|<25;"
      strPrint = "หน่วยงาน|" & mData(Index, COL.C_ORG_FULLNAME) & "|"
      strPrint = strPrint & "วันที่" & defaultSpace & ThaiDate(mData(Index, COL.C_INV_DOC_DATE)) & "|"
      strPrint = strPrint & "เลขที่" & defaultSpace & mData(Index, COL.C_INV_DOC_NO) & ";"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      strFormat = "<8|<47|<45;"
      strPrint = "ที่อยู่|" & mData(Index, COL.C_ORG_FULL_ADDR)
      
       If (StrToDbl(mData(Index, COL.C_VAT_AMT)) > 0) Then
         strPrint = strPrint & "|เลขประจำตัวผู้เสียภาษี" & defaultSpace & Format_TaxId(mData(Index, COL.C_ORG_TAX_ID)) & ";"
      Else
         strPrint = strPrint & "|;"
      End If
      
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0.9|0")
      
      Call .FreeLine
      
      strFormat = "<8|92;"
      strPrint = "ผู้เช่า|" & mData(Index, COL.C_RENTER_FULLNAME) & ";"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      strFormat = "<8|92;"
      strPrint = "ที่อยู่|" & mData(Index, COL.C_RENTER_ADDR) & ";"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      Call .FreeLine
      
      strFormat = "<100|;"
      If mParam("PRINT_REF_DOC_NO") = "Y" Then
         strPrint = "อ้างอิงสัญญาเช่าเลขที่" & defaultSpace & mData(Index, COL.REF_DOC_NO) & "     ค่าเช่าประจำเดือน  " & mData(Index, COL.C_RENT_MONTH_NAME) & "|;"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .FreeLine
      Else
         strPrint = "ค่าเช่าประจำเดือน  " & mData(Index, COL.C_RENT_MONTH_NAME) & "|;"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .FreeLine
      End If
      
      .TableBorder = tbAll
      strFormat = "^5|^12|^5|^12|^5|^12|^5|^12|^5|^12|^15;"
      strPrint = "งวด|งานตาม" & vbNewLine & "หน้าที่ปกติ" & vbNewLine & "(W)|"
      strPrint = strPrint & "งวด|งานอื่นๆ" & vbNewLine & "ของกรมฯ" & vbNewLine & "(V)|"
      strPrint = strPrint & "งวด|งานฉุกเฉิน" & vbNewLine & "/บริการ" & vbNewLine & "สาธารณะ (C)|"
      strPrint = strPrint & "งวด|งานภายนอก" & vbNewLine & "/เอกชน" & vbNewLine & "(O)|"
      strPrint = strPrint & "งวด|รองาน" & vbNewLine & "(S)|รวม;"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      strFormat = "^5|>12|^5|>12|^5|>12|^5|>12|^5|>12|>15;"
      strPrint = mData(Index, COL.C_W_SEQ_NO) & "|" & Format_Money(mData(Index, COL.C_W_AMT)) & "|"
      strPrint = strPrint & mData(Index, COL.C_V_SEQ_NO) & "|" & Format_Money(mData(Index, COL.C_V_AMT)) & "|"
      strPrint = strPrint & mData(Index, COL.C_C_SEQ_NO) & "|" & Format_Money(mData(Index, COL.C_C_AMT)) & "|"
      strPrint = strPrint & mData(Index, COL.C_O_SEQ_NO) & "|" & Format_Money(mData(Index, COL.C_O_AMT)) & "|"
      strPrint = strPrint & mData(Index, COL.C_S_SEQ_NO) & "|" & Format_Money(mData(Index, COL.C_S_AMT)) & "|"
      strPrint = strPrint & Format_Money(mData(Index, COL.C_TOTAL_AMT))
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      
      If (StrToDbl(mData(Index, COL.C_VAT_AMT)) > 0) Then
         strFormat = ">85|>15;"
         strPrint = "ภาษีมูลค่าเพิ่ม|" & Format_Money(mData(Index, COL.C_VAT_AMT)) & "|"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         
      End If
      .TableBorder = tbNone
      
      dblTmpY = .currentY
      
      strFormat = "^!0|^73|>!12|>!15;"
      strPrint = "|" & "(  " & ConvertBathtoString(StrToDbl(mData(Index, COL.C_TOTAL_AMT)) + StrToDbl(mData(Index, COL.C_VAT_AMT))) & "  )|รวมทั้งสิ้น|" & Format_Money(CStr(StrToDbl(mData(Index, COL.C_TOTAL_AMT)) + StrToDbl(mData(Index, COL.C_VAT_AMT)))) & "|"
      
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 1, 4)
      Call DrawLineVerticalSpecial(mvsp, pcol, strFormat, 1, dblTmpY, .currentY)
      .currentY = .currentY + 30
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 4, 4)
      .currentY = .currentY - 30
      
      Call .FreeLine
      strFormat = "^6|<94;"
      strPrint = "|ตามรายละเอียดค่าเช่าที่แนบมาพร้อมนี้"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      If (StrToDbl(mData(Index, COL.C_VAT_AMT)) = 0) Then Call .FreeLine
      
      strFormat = ">40|^40|<20;"
      
      Call PrintSignature(Index, True)
      
   End With
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFaceSheet(Index As Long)
On Error GoTo ErrHandle
   
   If CBool(mParam("FORMAL")) Then
'      Call PrintFormmal(Index)
   Else
'     Call PrintNotice(Index)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFaceSheet")
   err.Raise gErrhandler.LastErrNo, "PrintFaceSheet", gErrhandler.LastErrMsg
End Sub


'Private Sub PrintFormmal(Index As Long)
'On Error GoTo ErrHandle
'
'   With mvsp
'      .TableBorder = tbNone
'      .FontSize = 14
'      .ThaiNumber = True
'      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, .currentY, 1600, 1900)
'
'      Call .FreeLine
'
'      strFormat = "<50|<25|<25;"
'      strPrint = "ที่ คค 0614/||กรมทางหลวง;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strPrint = "||" & mData(Index, COL.org_name) & ";"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strPrint = "||" & mData(Index, COL.C_ORG_SHORT_ADDR) & ";"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0|0.9")
'      While .currentY <= 2900
'         Call .FreeLine
'      Wend
'
'      strPrint = "|" & ThaiLongDate(mData(Index, COL.C_INV_DOC_DATE)) & "|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strFormat = "<15|<85;"
'      strPrint = "เรื่อง|แจ้งหนี้ค่าเช่าเครื่องจักรกล;"
'      .StartTable
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'         Call .TableCell(True, tcFontBold, 1, 1)
'      .EndTable
'
'
'      strPrint = "เรียน|" & mData(Index, COL.to_name) & ";"
'      .StartTable
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'         Call .TableCell(True, tcFontBold, 1, 1)
'      .EndTable
'
'      strPrint = "สิ่งที่แนบมาด้วย|1. รายละเอียดสรุปค่าเช่า;"
'      .StartTable
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'         Call .TableCell(True, tcFontBold, 1, 1)
'      .EndTable
'
'      strPrint = "|2. ใบแจ้งหนี้ค่าเช่า (EF15);"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'
'      Call PrintPayDetail(Index)
'
'      Call PrintSignature(Index)
'
'      Call .FreeLine
'      Call .FreeLine
'      Call .FreeLine
'      Call .FreeLine
'
'      strFormat = "<100|;"
'      strPrint = "สำนักเครื่องกลและสื่อสาร|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strFormat = "<100|;"
'      strPrint = "ส่วนบริหารเครื่องกล|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strFormat = "<100|;"
'      strPrint = "โทร. 0-2574-6338|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strFormat = "<100|;"
'      strPrint = "โทรสาร.  0-2574-5823|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'
''      While .currentY <= 2600
''         Call .FreeLine
''      Wend
'
'
'   End With
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintFormmal")
'   err.Raise gErrhandler.LastErrNo, "PrintFormmal", gErrhandler.LastErrMsg
'End Sub

'Private Sub PrintNotice(Index As Long)
'On Error GoTo ErrHandle
'
'Dim tmpPenWidth As Integer
'
'   With mvsp
'
'      .TableBorder = tbNone
'      .FontSize = 14
'      .ThaiNumber = CBool(mParam("THAI_NUMBER"))
'      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), .MarginLeft, .currentY, 1300, 1600)
'
'      Call .FreeLine
'
'      strFormat = "^100|;"
'      strPrint = "บันทึกข้อความ|;"
'      .StartTable
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'         Call .TableCell(True, tcFontBold, 1, 1)
'         Call .TableCell(16, tcFontSize, 1, 1)
'      .EndTable
'
'      Call .FreeLine
'      Call .FreeLine
'
'      strFormat = "^13|^5|<32|<10|^15|<10|^15;"
'      strPrint = "ส่วนราชการ||" & mData(Index, COL.org_name)
'      strPrint = strPrint & "|โทร|" & mData(Index, COL.C_ORG_TEL)
'      strPrint = strPrint & "|โทรสาร|" & mData(Index, COL.C_ORG_FAX) & "|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'
'      strFormat = "<10|<40|<10|<40;"
'      strPrint = "ที่|" & mData(Index, COL.doc_no) & "|วันที่|" & ThaiLongDate(mData(Index, COL.doc_date))
'      .StartTable
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'         Call .TableCell(True, tcFontBold, 1, 1)
'         Call .TableCell(True, tcFontBold, 1, 3)
'      .EndTable
'
'      strPrint = "เรื่อง|แจ้งหนี้ค่าเช่าเครื่องจักรกล||"
'      .StartTable
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'         Call .TableCell(True, tcFontBold, 1, 1)
'      .EndTable
'
'      tmpPenWidth = .PenWidth
'      .PenWidth = 5
'      strFormat = "<100|;"
'      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 1, 1)
'      .PenWidth = tmpPenWidth
'
'
'      Call .FreeLine
'      strFormat = "<10|<90;"
'      strPrint = "เรียน|" & mData(Index, COL.to_name)
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      Call PrintPayDetail(Index)
'
'      Call PrintSignature(Index)
'
'      Call .FreeLine
'      Call .FreeLine
'      Call .FreeLine
'      Call .FreeLine
'
'
'      strFormat = ">100|;"
'      strPrint = "/ตรวจ|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strPrint = "/ร่าง/ทาน|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strPrint = "/พิมพ์|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'   End With
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintNotice")
'   err.Raise gErrhandler.LastErrNo, "PrintNotice", gErrhandler.LastErrMsg
'End Sub

'Private Sub PrintPayDetail(Index As Long)
'On Error GoTo ErrHandle
'
'    With mvsp
'      '.TableBorder = tbAll
'      Call .FreeLine
'      strFormat = "<100|;"
'      strPrint = "           สำนักเครื่องกลและสื่อสาร  ขอแจ้งหนี้ค่าเช่าเครื่องจักรกล (EF15) " & mData(Index, COL.REF_DOC_NO) & "|"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'
'      strFormat = "<5|^3|^7|>13|<5|^5|^3|^7|>13|<5|^5|^3|^7|>14|5;"
'      strPrint = "รหัส|W|เป็นเงิน|" & Format_Number(mData(Index, COL.C_W_AMT)) & "|บาท|"
'      strPrint = strPrint & "รหัส|V|เป็นเงิน|" & Format_Number(mData(Index, COL.C_V_AMT)) & "|บาท|"
'      strPrint = strPrint & "รหัส|C|เป็นเงิน|" & Format_Number(mData(Index, COL.C_C_AMT)) & "|บาท;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      strFormat = "<5|^3|^7|>13|<5|^5|^3|^7|>13|<5|<15|>14|5;"
'      If StrToDbl(mData(Index, COL.C_VAT_AMT)) <= 0 Then
'         strPrint = "รหัส|O|เป็นเงิน|" & Format_Number(mData(Index, COL.C_O_AMT)) & "|บาท|"
'         strPrint = strPrint & "รหัส|S|เป็นเงิน|" & Format_Number(mData(Index, COL.C_S_AMT)) & "|บาท|"
'         strPrint = strPrint & "รวมเป็นเงินทั้งสิ้น|" & Format_Number(mData(Index, COL.C_TOTAL_AMT)) & "|บาท;"
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      Else
'         strPrint = "รหัส|O|เป็นเงิน|" & Format_Number(mData(Index, COL.C_O_AMT)) & "|บาท|"
'         strPrint = strPrint & "รหัส|S|เป็นเงิน|" & Format_Number(mData(Index, COL.C_S_AMT)) & "|บาท|"
'         strPrint = strPrint & "รวมภาษีมูลค่าเพิ่ม|" & Format_Number(mData(Index, COL.C_VAT_AMT)) & "|บาท;"
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'         strFormat = "<15|>13|<5|<67;"
'         strPrint = "รวมเป็นเงินทั้งสิ้น|" & Format_Number(mData(Index, COL.C_TOTAL_AMT)) & "|บาท|;"
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'      End If
'
'      strFormat = "<100|;"
'      strPrint = "(  " & ConvertBathtoString(StrToDbl(mData(Index, COL.C_TOTAL_AMT))) & "  )  "
'      strPrint = strPrint & " ตามรายละเอียดสรุปค่าเช่าที่แนบมาพร้อมหนี้|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'
'
'      Call .FreeLine
'
'      strFormat = "<100|;"
'      strPrint = "          จึงเรียนมาเพื่อโปรดตรวจสอบ และเบิกเงินงบประมาณรายจ่ายประจำปีงบประมาณ "
'      strPrint = strPrint & mData(Index, COL.C_BUDGET_YEAR) & " นำส่งเข้าบัญชีเงินทุนหมุนเวียน"
'      strPrint = strPrint & "ค่าเครื่องจักรกลของกรมทางหลวง รหัส " & mData(Index, COL.FUND_CODE)
'      strPrint = strPrint & " ต่อไปโดยด่วน ภายใน " & mData(Index, COL.DATE_DIF) & " วัน นับจากได้รับเอกสารแจ้งหนี้ "
'      strPrint = strPrint & "หากพบข้อผิดพลาดในการคิดค่าเช่า ขอให้ทักท้วงทันที "
'      strPrint = strPrint & "กรณีที่ได้เบิกจ่ายเงินแล้ว ยังสามารถเบิกชดเชย"
'      strPrint = strPrint & "หรือหักล้างกับใบแจ้งหนี้ในเดือนต่อไปได้ในปีงบประมาณเดียวกัน|;"
'      Call .AddTable_MAdj(strFormat, strPrint, pcol, "0.96|")
'
'
'    End With
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintPayDetail")
'   err.Raise gErrhandler.LastErrNo, "PrintPayDetail", gErrhandler.LastErrMsg
'End Sub

Private Sub PrintSignature(Index As Long, Optional bPrintExaminer As Boolean = False)
On Error GoTo ErrHandle
   With mvsp
         
'      Call .FreeLine
'      Call .FreeLine
      Call .FreeLine
         
      strFormat = ">30|^50|<20;"
      
      If bPrintExaminer Then
         strPrint = "|ตรวจสอบโดย|"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .FreeLine
      
         strPrint = "||"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
        ' Call DrawDotLine(mvsp, strFormat, 2, 2)
         
         strPrint = "|( " & mData(Index, COL.C_EXAMINER_NAME) & " )|"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         
         strPrint = "|" & mData(Index, COL.C_EXAMINER_POS) & "|"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .FreeLine
         Call .FreeLine
      End If
      
      
      strPrint = "||"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      'Call DrawDotLine(mvsp, strFormat, 2, 2)
      
      strPrint = "|( " & mData(Index, COL.C_SIGNATORY_NAME) & " )|"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      strPrint = "|" & mData(Index, COL.C_SIGNATORY_POS1) & "|"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      strPrint = "|" & mData(Index, COL.C_SIGNATORY_POS2) & "|"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      strPrint = "|" & mData(Index, COL.C_SIGNATORY_POS3) & "|"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignature")
   err.Raise gErrhandler.LastErrNo, "PrintSignature", gErrhandler.LastErrMsg
End Sub

