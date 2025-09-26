VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF203"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "เพิ่มหนี้ / ลดหนี้ / แก้ไขรหัสค่าเช่า"
Private Const SCREEN_ID = "ACCF203"
Private Const C_ORIENTATION = orPortrait
Private Enum COL_DETAIL
   W_AMT
   V_AMT
   C_AMT
   O_AMT
   S_AMT
   VAT_AMT
   TOTAL_AMT
   count
End Enum

Private Enum COL
   DCC_ID
   SEND_RENT_ID
   org_name
   Org_FullName
   org_addr_no
   org_addr_moo
   org_addr_building
   org_addr_road
   org_addr_tumbon
   org_addr_amphur
   org_addr_postcode
   org_full_addr
   Org_SHORT_ADDR
   org_prv_name
   org_prv_code
   DCC_DOC_TYPE
   CHANGE_DESC
   CHANGE_AMT
   DATE_DIF
   Org_Tel
   ORG_FAX
   ORG_TAX_ID
   DCC_DOC_DATE
   DCC_DOC_NO
   doc_date
   doc_no
   REF_INV_DOC_DATE
   REF_INV_DOC_NO
   INV_DOC_DATE
   INV_DOC_NO
   inv_amt
   DN_AMT
   REF_DOC_NO
   RENTER_FULLNAME
   RENTER_ADDR
   RENTER_TEL
   RENTER_FAX
   REC_NAME
   REC_POS
   examiner_name
   examiner_pos
   signatory_name
   signatory_pos1
   signatory_pos2
   signatory_pos3
   to_name
   BUDGET_YEAR
   DUE_DATE
   FUND_CODE
   FUND_ACC_CODE
   REF_FLAG
   RENT_MONTH_NAME
   count
End Enum


Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private mData As CgrdArray
Private mColl As Collection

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
Dim strprint As String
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
Dim tmpArray As CgrdArray
Dim tmpArray2 As CgrdArray
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim i As Long
Dim j As Long
Dim pdata() As String
Dim pData2() As String
Dim sTmp As String

   GetData = False
   
   Set mColl = New Collection
   Set mData = New CgrdArray
   Call mData.Init(COL.count)
   
   pSASD = mParam("PSASD")
   
   If Not CallService(gSaSc, "A2_RepACCF203", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
     
'   Call mArray.Init(COL.C_COUNT)
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   For i = 0 To RowCount - 1
      ReDim pdata(0 To COL.count) As String
      Call cls.SetValue(i, "RECORD")
      
      pdata(COL.DCC_ID) = cls.GetValue(i)
      pdata(COL.SEND_RENT_ID) = cls.GetValue(i)
      pdata(COL.org_name) = cls.GetValue(i)
      pdata(COL.Org_FullName) = cls.GetValue(i)
      pdata(COL.org_addr_no) = cls.GetValue(i)
      pdata(COL.org_addr_moo) = cls.GetValue(i)
      pdata(COL.org_addr_building) = cls.GetValue(i)
      pdata(COL.org_addr_road) = cls.GetValue(i)
      pdata(COL.org_addr_tumbon) = cls.GetValue(i)
      pdata(COL.org_addr_amphur) = cls.GetValue(i)
      pdata(COL.org_addr_postcode) = cls.GetValue(i)
      pdata(COL.org_prv_name) = cls.GetValue(i)
      pdata(COL.org_prv_code) = cls.GetValue(i)
      pdata(COL.Org_Tel) = cls.GetValue(i)
      pdata(COL.ORG_FAX) = cls.GetValue(i)
      pdata(COL.ORG_TAX_ID) = cls.GetValue(i)
      pdata(COL.DCC_DOC_NO) = cls.GetValue(i)
      pdata(COL.DCC_DOC_DATE) = cls.GetValue(i)
      pdata(COL.doc_no) = cls.GetValue(i)
      pdata(COL.doc_date) = cls.GetValue(i)
      pdata(COL.REF_INV_DOC_NO) = cls.GetValue(i)
      pdata(COL.REF_INV_DOC_DATE) = cls.GetValue(i)
      pdata(COL.INV_DOC_NO) = cls.GetValue(i)
      pdata(COL.INV_DOC_DATE) = cls.GetValue(i)
      pdata(COL.inv_amt) = cls.GetValue(i)
      pdata(COL.DN_AMT) = cls.GetValue(i)
      pdata(COL.RENTER_FULLNAME) = cls.GetValue(i)
      pdata(COL.RENTER_ADDR) = cls.GetValue(i)
      pdata(COL.RENTER_TEL) = cls.GetValue(i)
      pdata(COL.RENTER_FAX) = cls.GetValue(i)
      pdata(COL.examiner_name) = cls.GetValue(i)
      pdata(COL.examiner_pos) = cls.GetValue(i)
      pdata(COL.to_name) = cls.GetValue(i)
      pdata(COL.signatory_name) = cls.GetValue(i)
      pdata(COL.signatory_pos1) = cls.GetValue(i)
      pdata(COL.signatory_pos2) = cls.GetValue(i)
      pdata(COL.signatory_pos3) = cls.GetValue(i)
      pdata(COL.REC_NAME) = cls.GetValue(i)
      pdata(COL.REC_POS) = cls.GetValue(i)
      pdata(COL.BUDGET_YEAR) = cls.GetValue(i)
      pdata(COL.DATE_DIF) = cls.GetValue(i)
      pdata(COL.FUND_CODE) = cls.GetValue(i)
      pdata(COL.FUND_ACC_CODE) = cls.GetValue(i)
      pdata(COL.DCC_DOC_TYPE) = cls.GetValue(i)
      pdata(COL.REF_FLAG) = cls.GetValue(i)
      pdata(COL.RENT_MONTH_NAME) = cls.GetValue(i)
      pdata(COL.REF_DOC_NO) = gSaSc.SASDGetValue(rcode, "REF_DOC_NO[" & i & "]")

      With sAddr
         .addrAmphur = pdata(COL.org_addr_amphur)
         .addrBuilding = pdata(COL.org_addr_building)
         .addrMoo = pdata(COL.org_addr_moo)
         .addrNo = pdata(COL.org_addr_no)
         .addrPostCode = pdata(COL.org_addr_postcode)
         .addrPrvCode = pdata(COL.org_prv_code)
         .addrPrvName = pdata(COL.org_prv_name)
         .addrRoad = pdata(COL.org_addr_road)
         .addrTumbon = pdata(COL.org_addr_tumbon)
      End With

      pdata(COL.org_full_addr) = Format_Address(sAddr, full_addr)
      pdata(COL.Org_SHORT_ADDR) = Format_Address(sAddr, SHORT_ADDR)

      Set tmpArray = New CgrdArray
      Set tmpArray2 = New CgrdArray
      Call tmpArray.Init(COL_DETAIL.count)
      Call tmpArray2.Init(COL_DETAIL.count)
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "AMT_RC[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, 1, rcode)
      
      For j = 0 To rowcount2 - 1
         
         ReDim pData2(0 To COL_DETAIL.count) As String
         Call cls2.SetValue(j, "RECORD_AMT[" & i & "]")
         pData2(COL_DETAIL.W_AMT) = cls2.GetValue(j)
         pData2(COL_DETAIL.V_AMT) = cls2.GetValue(j)
         pData2(COL_DETAIL.C_AMT) = cls2.GetValue(j)
         pData2(COL_DETAIL.O_AMT) = cls2.GetValue(j)
         pData2(COL_DETAIL.S_AMT) = cls2.GetValue(j)
         pData2(COL_DETAIL.VAT_AMT) = cls2.GetValue(j)
         pData2(COL_DETAIL.TOTAL_AMT) = CStr(StrToDbl(pData2(COL_DETAIL.W_AMT)) + _
                                          StrToDbl(pData2(COL_DETAIL.V_AMT)) + _
                                          StrToDbl(pData2(COL_DETAIL.C_AMT)) + _
                                          StrToDbl(pData2(COL_DETAIL.O_AMT)) + _
                                          StrToDbl(pData2(COL_DETAIL.S_AMT)))
         tmpArray.Add pData2
      Next j
      
      Call CloneCGridArray(tmpArray, tmpArray2)
      mColl.Add tmpArray2
      
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "RC_2[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, 1, rcode)
      For j = 0 To rowcount2 - 1
         Call cls2.SetValue(j, "RECORD_2[" & i & "]")
         pdata(COL.CHANGE_DESC) = cls.GetValue(j)
         pdata(COL.CHANGE_AMT) = cls.GetValue(j)
      Next j
     
      mData.Add pdata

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
Dim pdata() As String
Dim Row As Long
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

Private Sub PrintDetail(Index As Long)
On Error GoTo ErrHandle
   Dim i As Long
   Dim defaultSpace As String
   Dim tmpArray As CgrdArray
   
   Set tmpArray = New CgrdArray
   Call CloneCGridArray(mColl(Index), tmpArray)
   With mvsp
      defaultSpace = Space$(5)
      .TableBorder = tbNone
      .FontSize = 14
      
      strFormat = "^!87|^!13;"
      
      If mData(Index, COL.DCC_DOC_TYPE) = "DN" Then
         strprint = "|แบบ EF15/1;"
      ElseIf mData(Index, COL.DCC_DOC_TYPE) = "CN" Then
         strprint = "|แบบ EF15/2;"
      ElseIf mData(Index, COL.DCC_DOC_TYPE) = "CC" Then
         strprint = "|แบบ EF15/3;"
      End If
      
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 2, 2)
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 2, 2)
      
      strFormat = "^100|;"
      strprint = EF_HEADER & "|;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(18, tcFontSize, 1, 1)
      .EndTable
      
      strFormat = "^100|;"
      strprint = GetDccDocTypeName(mData(Index, COL.DCC_DOC_TYPE)) & "|;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(16, tcFontSize, 1, 1)
      .EndTable
      
      Call .FreeLine
      
      strFormat = "^50|<25|<25;"
      strprint = "|วันที่  " & ThaiDate(mData(Index, COL.DCC_DOC_DATE))
      strprint = strprint & "|เลขที่  " & mData(Index, COL.DCC_DOC_NO)
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
       If StrToDbl(tmpArray(2, COL_DETAIL.VAT_AMT)) > 0 Then
         strFormat = "^50|<50;"
         strprint = "|เลขประจำตัวผู้เสียภาษี  " & Format_TaxId(mData(Index, COL.ORG_TAX_ID))
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      End If
      
      strFormat = "<9|<81;"
      strprint = "หน่วยงาน|" & mData(Index, COL.Org_FullName) & ";"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      strFormat = "<8|92;"
      strprint = "ที่อยู่|" & mData(Index, COL.Org_SHORT_ADDR) & ";"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      Call .FreeLine
      
      strFormat = "<8|92;"
      strprint = "ผู้เช่า|" & mData(Index, COL.RENTER_FULLNAME) & ";"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      strFormat = "<8|92;"
      strprint = "ที่อยู่|" & mData(Index, COL.RENTER_ADDR) & ";"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
'      Call .FreeLine
      
      strFormat = "<100|;"
      strprint = ""
      If mData(Index, COL.REF_INV_DOC_NO) <> "" Then
         strprint = "อ้างถึงหนังสือที่  " & mData(Index, COL.REF_INV_DOC_NO) & "   ลงวันที่  " & mData(Index, COL.REF_INV_DOC_DATE)
         
      ElseIf mData(Index, COL.REF_DOC_NO) <> "" Then
         strprint = "อ้างอิงสัญญาเช่าเลขที่ " & defaultSpace & mData(Index, COL.REF_DOC_NO) & "|;"
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      End If
      
      strprint = strprint & "   ประจำเดือน " & mData(Index, COL.RENT_MONTH_NAME) & vbCrLf & _
                         "ใบแจ้งหนี้เลขที่  " & mData(Index, COL.INV_DOC_NO) & "   ลงวันที่   " & mData(Index, COL.INV_DOC_DATE) & "|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      Call .FreeLine

      strFormat = "<8|<92;"

      If mData(Index, COL.DCC_DOC_TYPE) = "DN" Then
         strprint = "|" & ACC_ORG_NAME & " ได้เดบิตบัญชีของท่านตามรายการต่อไปนี้;"
      ElseIf mData(Index, COL.DCC_DOC_TYPE) = "CN" Then
         strprint = "|" & ACC_ORG_NAME & " ได้เครดิตบัญชีของท่านตามรายการต่อไปนี้;"
      ElseIf mData(Index, COL.DCC_DOC_TYPE) = "CC" Then
         strprint = "|" & ACC_ORG_NAME & " ได้แก้ไขรหัสค่าเช่าของท่านตามรายการต่อไปนี้;"
      End If

      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      .TableBorder = tbColumns
      strFormat = "^!0|^13|^!87;"
      strprint = "||รหัสการปฏิบัติงาน"
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 2, 3)
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      strFormat = "^!0|^13|^14|^14|^14|^14|^14|^!17;"
      strprint = "|" & "รายงาน|งานตาม" & vbNewLine & "หน้าที่ปกติ" & vbNewLine & "(W)|"
      strprint = strprint & "งานอื่นๆ" & vbNewLine & "ของกรมฯ" & vbNewLine & "(V)|"
      strprint = strprint & "งานฉุกเฉิน" & vbNewLine & "/บริการ" & vbNewLine & "สาธารณะ (C)|"
      strprint = strprint & "งานภายนอก" & vbNewLine & "/เอกชน" & vbNewLine & "(O)|"
      strprint = strprint & "รองาน" & vbNewLine & "(S)|รวม;"
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 3, 8)
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      Set tmpArray = New CgrdArray
      Call CloneCGridArray(mColl(Index), tmpArray)
      .TableBorder = tbAll
      strFormat = "<13|>14|>14|>14|>14|>14|>17;"
      For i = 1 To tmpArray.ItemCount
         If i = 1 Then
            strprint = "รวมค่าเช่าเดิม"
         ElseIf i = 2 Then
            strprint = "ค่าเช่าที่ถูกต้อง"
         Else
            strprint = "ผลต่าง"
         End If
         strprint = strprint & "|" & Format_Money(tmpArray(i, COL_DETAIL.W_AMT))
         strprint = strprint & "|" & Format_Money(tmpArray(i, COL_DETAIL.V_AMT))
         strprint = strprint & "|" & Format_Money(tmpArray(i, COL_DETAIL.C_AMT))
         strprint = strprint & "|" & Format_Money(tmpArray(i, COL_DETAIL.O_AMT))
         strprint = strprint & "|" & Format_Money(tmpArray(i, COL_DETAIL.S_AMT))
         strprint = strprint & "|" & Format_Money(tmpArray(i, COL_DETAIL.TOTAL_AMT))
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      Next i
      
      
      If StrToDbl(tmpArray(2, COL_DETAIL.VAT_AMT)) > 0 Then
         strFormat = ">83|>17;"
         
         strprint = "ภาษีมูลค่าเพิ่มเดิม|" & Format_Money(tmpArray(1, COL_DETAIL.VAT_AMT))
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         
         strprint = "ภาษีมูลค่าเพิ่มที่ถูกต้อง|" & Format_Money(tmpArray(2, COL_DETAIL.VAT_AMT))
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         
         strprint = "รวมผลต่างของภาษีมูลค่าเพิ่ม|" & Format_Money(tmpArray(3, COL_DETAIL.VAT_AMT))
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         
         .TableBorder = tbBox
         strFormat = "^69|>!14|>!17;"
         strprint = "(  " & ConvertBathtoString(StrToDbl(tmpArray(3, COL_DETAIL.TOTAL_AMT)) + StrToDbl(tmpArray(3, COL_DETAIL.VAT_AMT))) & _
                           "  )|รวมทั้งสิ้น|" & Format_Money(CStr(Abs(StrToDbl(tmpArray(3, COL_DETAIL.VAT_AMT)) + StrToDbl(tmpArray(3, COL_DETAIL.TOTAL_AMT)))))
         If mData(Index, COL.DCC_DOC_TYPE) <> "CC" Then Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         
      End If
      
'      .FreeLine
      
      .TableBorder = tbNone
      strFormat = "^6|<94;"
      strprint = "|เหตุผลในการ" & GetDccDocTypeName(mData(Index, COL.DCC_DOC_TYPE), False)
      strprint = strprint & " เนื่องจากมีการเปลี่ยนแปลงข้อมูลการปฏิบัติงานของเครื่องจักร"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")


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
      Call PrintFormmal(Index)
   Else
     Call PrintNotice(Index)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFaceSheet")
   err.Raise gErrhandler.LastErrNo, "PrintFaceSheet", gErrhandler.LastErrMsg
End Sub


Private Sub PrintFormmal(Index As Long)
On Error GoTo ErrHandle
   
   With mvsp
      .TableBorder = tbNone
      .FontSize = 14
      .ThaiNumber = True
      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, .currentY, 1600, 1900)

      Call .FreeLine

      strFormat = "<50|<25|<25;"
      strprint = "ที่ คค 0614/||กรมทางหลวง;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      strprint = "||" & mData(Index, COL.org_name) & ";"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      strprint = "||" & mData(Index, COL.Org_SHORT_ADDR) & ";"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "0|0|0.9")
      While .currentY <= 2900
         Call .FreeLine
      Wend

      strprint = "|" & ThaiLongDate(mData(Index, COL.DCC_DOC_DATE)) & "|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      strFormat = "<15|<85;"
      strprint = "เรื่อง|แจ้งหนี้ค่าเช่าเครื่องจักรกล;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable


      strprint = "เรียน|" & mData(Index, COL.to_name) & ";"
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable

      strprint = "สิ่งที่แนบมาด้วย|1. รายละเอียดสรุปค่าเช่า;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable

      strprint = "|2. ใบแจ้งหนี้ค่าเช่า (EF15);"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")


      Call PrintPayDetail(Index)

      Call PrintSignature(Index)

      Call .FreeLine
      Call .FreeLine
      Call .FreeLine
      Call .FreeLine

      strFormat = "<100|;"
      strprint = "สำนักเครื่องกลและสื่อสาร|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      strFormat = "<100|;"
      strprint = "ส่วนบริหารเครื่องกล|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      strFormat = "<100|;"
      strprint = "โทร. 0-2574-6338|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      strFormat = "<100|;"
      strprint = "โทรสาร.  0-2574-5823|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFormmal")
   err.Raise gErrhandler.LastErrNo, "PrintFormmal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintNotice(Index As Long)
On Error GoTo ErrHandle

Dim tmpPenWidth As Integer

   With mvsp
   
      .TableBorder = tbNone
      .FontSize = 14
      .ThaiNumber = CBool(mParam("THAI_NUMBER"))
      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), .MarginLeft, .currentY, 1300, 1600)
      
      Call .FreeLine
      
      strFormat = "^100|;"
      strprint = "บันทึกข้อความ|;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(16, tcFontSize, 1, 1)
      .EndTable
      
      Call .FreeLine
      Call .FreeLine
      
      strFormat = "^13|^5|<32|<10|^15|<10|^15;"
      strprint = "ส่วนราชการ||" & mData(Index, COL.org_name)
      strprint = strprint & "|โทร|" & mData(Index, COL.Org_Tel)
      strprint = strprint & "|โทรสาร|" & mData(Index, COL.ORG_FAX) & "|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      
      strFormat = "<10|<40|<10|<40;"
      strprint = "ที่|" & mData(Index, COL.doc_no) & "|วันที่|" & ThaiLongDate(mData(Index, COL.doc_date))
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(True, tcFontBold, 1, 3)
      .EndTable
      
      strprint = "เรื่อง|แจ้งหนี้ค่าเช่าเครื่องจักรกล||"
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable
      
      tmpPenWidth = .PenWidth
      .PenWidth = 5
      strFormat = "<100|;"
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 1, 1)
      .PenWidth = tmpPenWidth
      
      
      Call .FreeLine
      strFormat = "<10|<90;"
      strprint = "เรียน|" & mData(Index, COL.to_name)
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      Call PrintPayDetail(Index)

      Call PrintSignature(Index)

      Call .FreeLine
      Call .FreeLine
      Call .FreeLine
      Call .FreeLine


      strFormat = ">100|;"
      strprint = "/ตรวจ|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      strprint = "/ร่าง/ทาน|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

      strprint = "/พิมพ์|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")

   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintNotice")
   err.Raise gErrhandler.LastErrNo, "PrintNotice", gErrhandler.LastErrMsg
End Sub

Private Function GetDccDocTypeName(DccDocType As String, Optional bFullName As Boolean = True)
On Error GoTo ErrHandle
   If bFullName Then
      Select Case DccDocType
         Case "DN": GetDccDocTypeName = "ใบเพิ่มหนี้ค่าเช่า (Debit Note)"
         Case "CN": GetDccDocTypeName = "ใบลดหนี้ค่าเช่า (Credit Note)"
         Case "CC": GetDccDocTypeName = "ใบขอแก้ไขรหัสค่าเช่า"
      End Select
   Else
      Select Case DccDocType
         Case "DN": GetDccDocTypeName = "เพิ่มหนี้"
         Case "CN": GetDccDocTypeName = "ลดหนี้"
         Case "CC": GetDccDocTypeName = "ขอแก้ไข"
      End Select
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDccDocTypeName")
   err.Raise gErrhandler.LastErrNo, "GetDccDocTypeName", gErrhandler.LastErrMsg
End Function
Private Sub PrintPayDetail(Index As Long)
On Error GoTo ErrHandle
    
    With mvsp
      '.TableBorder = tbAll
      Call .FreeLine
      
      strFormat = "<100|;"
      
      If mData(Index, COL.DCC_DOC_TYPE) = "DN" Or mData(Index, COL.DCC_DOC_TYPE) = "CN" Then
         strprint = "           ตามที่สำนักเครื่องกลและสื่อสาร ได้แจ้งหนี้ค่าเช่าเครื่องจักรกล (EF15) "
         If mData(Index, COL.REF_INV_DOC_NO) <> "" Then
            strprint = strprint & " ตามหนังสือที่ " & mData(Index, COL.REF_INV_DOC_NO)
            strprint = strprint & " ลงวันที่ " & ThaiLongDate(mData(Index, COL.REF_INV_DOC_DATE))
         End If
         strprint = strprint & " จำนวนเงิน " & Format_Money(mData(Index, COL.inv_amt))
         strprint = strprint & " เนื่องจากมีการ เปลี่ยนแปลงข้อมูลการปฏิบัติงานของเครื่องจักร ดังนั้นจึงขอส่งใบ "
         strprint = strprint & GetDccDocTypeName(mData(Index, COL.DCC_DOC_TYPE))
         strprint = strprint & "จำนวนเงินทั้งสิ้น " & Format_Money(mData(Index, COL.DN_AMT))
         strprint = strprint & " ( " & ConvertBathtoString(StrToDbl(mData(Index, COL.DN_AMT))) & " ) "
         strprint = strprint & " ตามรายละเอียดสรุปค่าเช่าที่แนบมาพร้อมนี้เพื่อใช้ประกอบ  การเบิกจ่ายกับใบแจ้งหนี้เดิม "
      Else
         strprint = "           "
         If mData(Index, COL.REF_INV_DOC_NO) <> "" Then
            strprint = strprint & " ตามหนังสือที่ " & mData(Index, COL.REF_INV_DOC_NO)
            strprint = strprint & " " & ThaiLongDate(mData(Index, COL.REF_INV_DOC_DATE))
            strprint = strprint & " ขอแก้ไขรหัส " & mData(Index, COL.CHANGE_DESC)
            strprint = strprint & " อ้างอิงสัญญาเช่าเลขที่ " & mData(Index, COL.REF_DOC_NO)
            strprint = strprint & " จำนวนเงิน " & Format_Number(mData(Index, COL.DN_AMT))
            strprint = strprint & " ( " & ConvertBathtoString(mData(Index, COL.DN_AMT)) & " ) "
         Else
            strprint = strprint & " ตามสัญญาเช่าเลขที่ " & mData(Index, COL.REF_DOC_NO)
            strprint = strprint & " ขอแก้ไขรหัส " & mData(Index, COL.CHANGE_DESC)
            strprint = strprint & " จำนวนเงิน " & Format_Number(mData(Index, COL.DN_AMT))
            strprint = strprint & " ( " & ConvertBathtoString(StrToDbl(mData(Index, COL.DN_AMT))) & " ) "
         End If
            strprint = strprint & " ดังนั้น สำนักเครื่องกลและสื่อสารจึงขอส่งใบแก้ไขรหัสค่าเช่าตามเอกสารแนบ "
      End If
      Call .AddTable_MAdj(strFormat, strprint & "|;", pcol, "")


      Call .FreeLine

      strFormat = "<100|;"
      strprint = "          จึงเรียนมาเพื่อโปรดตรวจสอบ และเบิกเงินงบประมาณรายจ่ายประจำปีงบประมาณ "
      strprint = strprint & mData(Index, COL.BUDGET_YEAR) & " นำส่งเข้าบัญชีเงินทุนหมุนเวียน"
      strprint = strprint & "ของกรมทางหลวง รหัส " & mData(Index, COL.FUND_CODE)
      strprint = strprint & " ต่อไปโดยด่วน ภายใน " & mData(Index, COL.DATE_DIF)
      strprint = strprint & "นับจากได้รับเอกสาร" & GetDccDocTypeName(mData(Index, COL.DCC_DOC_TYPE)) & "|;"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "0.96|")


    End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintPayDetail")
   err.Raise gErrhandler.LastErrNo, "PrintPayDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintSignature(Index As Long, Optional bPrintExaminer As Boolean = False)
On Error GoTo ErrHandle

   Dim dblTextHeight As Double
   Dim intLineForCal As Integer
   With mvsp
      
      Call .FreeLine
'      Call .FreeLine
'      .TableBorder = tbAll
      strFormat = ">30|^65|<5;"
      
      If bPrintExaminer Then
         While .currentY <= 11000
            .FreeLine
         Wend
         
         strprint = "|ตรวจสอบโดย|"
         
         intLineForCal = 10
         
         If mData(Index, COL.signatory_pos2) <> "" Then
            intLineForCal = intLineForCal + 1
         End If
         
         If mData(Index, COL.signatory_pos3) <> "" Then
            intLineForCal = intLineForCal + 1
         End If
         
         dblTextHeight = 0
         Call CalTable(mvsp, pcol, "<100|;", strprint, dblTextHeight)
         If (.currentY + (dblTextHeight * intLineForCal) > (.PageHeight - .MarginBottom)) Then
            .NewPage
         End If
         
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .FreeLine
      
         strprint = "||"
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
         
         strprint = "|( " & mData(Index, COL.examiner_name) & " )|"
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         
         strprint = "|" & mData(Index, COL.examiner_pos) & "|"
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
         Call .FreeLine
      End If
      
      
      strprint = "||"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      strprint = "|( " & mData(Index, COL.signatory_name) & " )|"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      strprint = "|" & mData(Index, COL.signatory_pos1) & "|"
      Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      
      If mData(Index, COL.signatory_pos2) <> "" Then
         strprint = "|" & mData(Index, COL.signatory_pos2) & "|"
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      End If
      
      If mData(Index, COL.signatory_pos3) <> "" Then
         strprint = "|" & mData(Index, COL.signatory_pos3) & "|"
         Call .AddTable_MAdj(strFormat, strprint, pcol, "")
      End If
      
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignature")
   err.Raise gErrhandler.LastErrNo, "PrintSignature", gErrhandler.LastErrMsg
End Sub

