VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF215"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "ใบแจ้งเตือนค้างชำระ"
Private Const SCREEN_ID = "ACCF215"
Private Const C_ORIENTATION = orPortrait

Private Type F215Type
   pur_inv_id As String
   budget_year As String
   pur_inv_no As String
   pur_inv_date As String
   bs_check_date As String
   org_id As String
   org_fullcode As String
   org_name As String
   org_addr_no As String
   org_addr_moo As String
   org_addr_building As String
   org_addr_road As String
   org_addr_tumbon As String
   org_addr_amphur As String
   org_addr_postcode As String
   org_prv_name As String
   org_prv_code As String
   doc_no As String
   doc_date As String
   to_name As String
   tel As String
   fax As String
   create_user As String
   create_datetime As String
   update_user As String
   update_datetime As String
   renter_id As String
   renter_code As String
   renter_title_name As String
   renter_first_name As String
   renter_last_name As String
   doc_addr1 As String
   doc_tel As String
   doc_fax As String
   recorder_name As String
   recorder_pos As String
   examiner_name As String
   examiner_pos As String
   signatory_name As String
   signatory_pos1 As String
   signatory_pos2 As String
   signatory_pos3 As String
   org_full_addr As String
   org_short_adddr As String
   renter_full_name As String
   mData As CgrdArray
End Type
Private Enum COL
   REF_DOC_ID
   REF_DOC_TYPE
   REF_DOC_NO
   doc_no
   doc_date
   DUE_DATE
   INV_AMT
   SEND_AMT
   REMAIN_AMT
   count
End Enum

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String

Private mF125Data As F215Type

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
Dim StrFormat As String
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
   Dim StrFormat As String
   With mvsp
      
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
            
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      
      
      Call PrintHeaderFaceSheet
      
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


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim StrFormat As String
Dim pData() As String
Dim row As Long
Dim i As Long
   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "<50|^10|>18|^4|>18;"
      COLUMN_FORMAT = "<50|^10|^20|^20;"
      
      
      If Not GetData(errcode) Then Exit Function
      
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      .FontName = G_FONTNAMETOP

      .StartDoc (True)
         
         Call PrintFaceSheet
         
      .EndDoc
      
      
      End With
         

      
      
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pcol() As Long
Dim sAddr As OrgAddressType
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Long
Dim j As Long
Dim pData() As String
Dim sTmp As String
   GetData = False
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PUR_INV_NO", mParam("PUR_INV_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_GetPursueInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   
   mF125Data.pur_inv_no = gSaSc.SASDGetValue(rcode, "PUR_INV_NO")
   
   mF125Data.budget_year = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")
 
   mF125Data.pur_inv_date = gSaSc.SASDGetValue(rcode, "PUR_INV_DATE")
   mF125Data.bs_check_date = gSaSc.SASDGetValue(rcode, "BS_CHECK_DATE")
   mF125Data.org_fullcode = Format_Org(gSaSc.SASDGetValue(rcode, "ORG_FULLCODE"))
   mF125Data.org_id = gSaSc.SASDGetValue(rcode, "ORG_ID")
   mF125Data.org_name = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   sAddr.addrNo = gSaSc.SASDGetValue(rcode, "ORG_ADDR_NO")
   sAddr.addrMoo = gSaSc.SASDGetValue(rcode, "ORG_ADDR_MOO")
   sAddr.addrBuilding = gSaSc.SASDGetValue(rcode, "ORG_ADDR_BUILDING")
   sAddr.addrRoad = gSaSc.SASDGetValue(rcode, "ORG_ADDR_ROAD")
   sAddr.addrTumbon = gSaSc.SASDGetValue(rcode, "ORG_ADDR_TUMBON")
   sAddr.addrAmphur = gSaSc.SASDGetValue(rcode, "ORG_ADDR_AMPHUR")
   sAddr.addrPostCode = gSaSc.SASDGetValue(rcode, "ORG_ADDR_POSTCODE")
   sAddr.addrPrvName = gSaSc.SASDGetValue(rcode, "ORG_PRV_NAME")
   sAddr.addrPrvCode = gSaSc.SASDGetValue(rcode, "ORG_PRV_CODE")
   mF125Data.org_full_addr = Format_Address(sAddr, full_addr)
   mF125Data.org_short_adddr = Format_Address(sAddr, short_addr)
   mF125Data.doc_no = gSaSc.SASDGetValue(rcode, "DOC_NO")
   mF125Data.doc_date = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   mF125Data.tel = gSaSc.SASDGetValue(rcode, "TEL")
   mF125Data.fax = gSaSc.SASDGetValue(rcode, "FAX")
'   mF125Data. = GetRenterTypeDesc(gSaSc.SASDGetValue(rcode, "RENTER_TYPE"))
   mF125Data.renter_code = gSaSc.SASDGetValue(rcode, "RENTER_CODE")
   mF125Data.renter_full_name = Format_RenterName(gSaSc.SASDGetValue(rcode, "RENTER_TITLE_NAME"), _
                           gSaSc.SASDGetValue(rcode, "RENTER_FIRST_NAME"), gSaSc.SASDGetValue(rcode, "RENTER_LAST_NAME"))
   mF125Data.doc_addr1 = gSaSc.SASDGetValue(rcode, "DOC_ADDR1")
   mF125Data.doc_tel = gSaSc.SASDGetValue(rcode, "DOC_TEL")
   mF125Data.doc_fax = gSaSc.SASDGetValue(rcode, "DOC_FAX")
   mF125Data.to_name = gSaSc.SASDGetValue(rcode, "TO_NAME")
   mF125Data.recorder_name = gSaSc.SASDGetValue(rcode, "RECORDER_NAME")
   mF125Data.recorder_pos = gSaSc.SASDGetValue(rcode, "RECORDER_POS")
   mF125Data.signatory_name = gSaSc.SASDGetValue(rcode, "SIGNATORY_NAME")
   mF125Data.signatory_pos1 = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS1")
   mF125Data.signatory_pos2 = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS2")
   mF125Data.signatory_pos3 = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS3")
   mF125Data.examiner_name = gSaSc.SASDGetValue(rcode, "EXAMINER_NAME")
   mF125Data.examiner_pos = gSaSc.SASDGetValue(rcode, "EXAMINER_POS")


   Set mF125Data.mData = New CgrdArray
   Call mF125Data.mData.Init(COL.count)
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode)
   mF125Data.mData.Clear
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
     
      Call cls.SetValue(i, "RECORD")
      pData(COL.REF_DOC_ID) = cls.GetValue(i)
      pData(COL.REF_DOC_TYPE) = cls.GetValue(i)
      pData(COL.REF_DOC_NO) = cls.GetValue(i)
      pData(COL.doc_no) = cls.GetValue(i)
      pData(COL.doc_date) = cls.GetValue(i)
      pData(COL.DUE_DATE) = cls.GetValue(i)
      pData(COL.INV_AMT) = cls.GetValue(i)
      pData(COL.SEND_AMT) = cls.GetValue(i)
      pData(COL.REMAIN_AMT) = cls.GetValue(i)
      mF125Data.mData.Add pData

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

Private Sub PrintHeaderFaceSheet()
On Error GoTo ErrHandle
   
   If CBool(mParam("FORMAL")) Then
      If mvsp.CurrentPage > 1 Then
         mvsp.FreeLine
         mvsp.FreeLine
      End If
   Else
      Call PrintHeaderNotice
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderFaceSheet")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderFaceSheet", gErrhandler.LastErrMsg
End Sub
Private Sub PrintFaceSheet()
On Error GoTo ErrHandle

   
   If CBool(mParam("FORMAL")) Then
      Call PrintFormmal
   Else
      Call PrintNotice
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFaceSheet")
   err.Raise gErrhandler.LastErrNo, "PrintFaceSheet", gErrhandler.LastErrMsg
End Sub



Private Sub PrintFormmal()
On Error GoTo ErrHandle

   With mvsp
      .TableBorder = tbNone
      .FontSize = 14
      .ThaiNumber = CBool(mParam("THAI_NUMBER"))
      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, .currentY, 1600, 1900)

      Call .FreeLine

      StrFormat = "<50|<25|<25;"
      strprint = "ที่ คค 0614/||กรมทางหลวง;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      strprint = "||" & mF125Data.org_name & ";"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      strprint = "||" & mF125Data.org_short_adddr & ";"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "0|0|0.9")
      While .currentY <= 2900
         Call .FreeLine
      Wend

      strprint = "|" & ThaiLongDate(mF125Data.pur_inv_date) & "|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      StrFormat = "<15|<85;"
      strprint = "เรื่อง|แจ้งหนี้ค่าเช่าเครื่องจักรกล;"
      .StartTable
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable


      strprint = "เรียน|" & mF125Data.to_name & ";"
      .StartTable
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable

      strprint = "สิ่งที่แรบมาด้วย|1. รายละเอียดสรุปค่าเช่า;"
      .StartTable
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable

      strprint = "|2. ใบแจ้งหนี้ค่าเช่า (EF15);"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")


      Call PrintPayDetail

      Call PrintSignature

      Call .FreeLine
      Call .FreeLine

      StrFormat = "<100|;"
      strprint = "สำนักเครื่องกลและสื่อสาร|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      StrFormat = "<100|;"
      strprint = "ส่วนบริหารเครื่องกล|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      StrFormat = "<100|;"
      strprint = "โทร. 0-2574-6338|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      StrFormat = "<100|;"
      strprint = "โทรสาร.  0-2574-5823|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")


'      While .currentY <= 2600
'         Call .FreeLine
'      Wend


   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFormmal")
   err.Raise gErrhandler.LastErrNo, "PrintFormmal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderNotice()
On Error GoTo ErrHandle
   Dim tmpPenWidth As Integer
   With mvsp

      .TableBorder = tbNone
      .FontSize = 14
      .ThaiNumber = CBool(mParam("THAI_NUMBER"))
      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), .MarginLeft, .currentY, 1300, 1600)

      Call .FreeLine

      StrFormat = "^100|;"
      strprint = "บันทึกข้อความ|;"
      .StartTable
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(16, tcFontSize, 1, 1)
      .EndTable

      Call .FreeLine
      Call .FreeLine

      StrFormat = "^13|^5|<32|<10|^15|<10|^15;"
      strprint = "ส่วนราชการ||" & mF125Data.org_name
      strprint = strprint & "|โทร|" & mF125Data.tel
      strprint = strprint & "|โทรสาร|" & mF125Data.fax & "|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")


      StrFormat = "<10|<40|<10|<40;"
      strprint = "ที่|" & mF125Data.doc_no & "|วันที่|" & IIf(mF125Data.doc_date <> "", ThaiLongDate(mF125Data.doc_date), "")
      .StartTable
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(True, tcFontBold, 1, 3)
      .EndTable

      strprint = "เรื่อง|แจ้งหนี้ค่าเช่าเครื่องจักรกล||"
      .StartTable
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable

      tmpPenWidth = .PenWidth
      .PenWidth = 5
      StrFormat = "<100|;"
      Call DrawLineHorizonSpecial(mvsp, pcol, StrFormat, 1, 1)
      .PenWidth = tmpPenWidth

      Call .FreeLine
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderNotice")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderNotice", gErrhandler.LastErrMsg
End Sub
Private Sub PrintNotice()
On Error GoTo ErrHandle

Dim StrFormat As String
Dim strprint As String
Dim tmpPenWidth As Integer

   With mvsp

      .TableBorder = tbNone
      .FontSize = 14
      .ThaiNumber = CBool(mParam("THAI_NUMBER"))

      StrFormat = "<10|<90;"
      strprint = "เรียน|" & mF125Data.to_name
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      Call PrintPayDetail

      Call PrintSignature

      Call .FreeLine
      Call .FreeLine
      Call .FreeLine
      Call .FreeLine


      StrFormat = ">100|;"
      strprint = "/ตรวจ|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      strprint = "/ร่าง/ทาน|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      strprint = "/พิมพ์|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintNotice")
   err.Raise gErrhandler.LastErrNo, "PrintNotice", gErrhandler.LastErrMsg
End Sub
Private Sub PrintPayDetail()
On Error GoTo ErrHandle
Dim i As Long
Dim StrFormat As String
Dim strprint As String
Dim remainAmt As Double
Dim txthi As Double
Dim Date1 As Date
Dim Date2 As Date

    With mvsp
      '.TableBorder = tbAll
      Call .FreeLine
      StrFormat = "<100|;"
      strprint = "             สำนักเครื่องกลและสื่อสาร ได้ตรวจสอบรายงานเงินฝากกระทรวงการคลัง ณ วันที่ "
      strprint = strprint & ThaiLongDate(mF125Data.pur_inv_date)
      strprint = strprint & " ไม่ปรากฏการนำส่งเงินค่าเช่าเครื่องจักรกลของ "
      strprint = strprint & mF125Data.renter_full_name
      strprint = strprint & " ตามเอกสารการแจ้งหนี้ค่าเช่าเครื่องจักรกลดังนี้ "
      strprint = strprint & "|"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      Call .FreeLine

      remainAmt = 0
      For i = 1 To mF125Data.mData.ItemCount
         StrFormat = ">5|<2|<8|^20|<5|^20|^13|^20|<7;"
         With mF125Data.mData
            strprint = i & "|."
            strprint = strprint & "|บันทึก ที่|" & .data(i, COL.doc_no)
            strprint = strprint & "|ลว|" & ThaiLongDate(.data(i, COL.doc_date))
            strprint = strprint & "|เป็นเงิน|" & Format_Money(.data(i, COL.INV_AMT))
            strprint = strprint & "|บาท"
         End With
         StrFormat = ">5|<2|<8|^20|<5|^20|^13|^20|<7;"
         
         If i = mF125Data.mData.ItemCount Then
            txthi = 0
            Call CalTable(mvsp, pcol, StrFormat, strprint, txthi)
            If CBool(mParam("FORMAL")) Then
                If .currentY + (txthi * 2) + (5652) > .PageHeight - (.MarginTop + .MarginBottom) Then
                  .NewPage
               End If
            Else
               If .currentY + (txthi * 2) + (6028.8) > .PageHeight - (.MarginTop + .MarginBottom) Then
                  .NewPage
               End If
            End If
         Else
            txthi = 0
            Call CalTable(mvsp, pcol, StrFormat, strprint, txthi)
            If .currentY + (txthi * 2) > .PageHeight - (.MarginTop + .MarginBottom) Then
               .NewPage
            End If
         End If
         
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call DrawDotLine(mvsp, StrFormat, 4, 4)
         Call DrawDotLine(mvsp, StrFormat, 6, 6)
         Call DrawDotLine(mvsp, StrFormat, 8, 8)

         StrFormat = ">5|^2|<15|^20|<7|^11|^20|<20;"
         With mF125Data.mData
            strprint = "||นำส่งแล้วจำนวน|" & Format_Money(.data(i, COL.SEND_AMT))
            strprint = strprint & "|บาท|ค้างจำนวน|" & Format_Money(.data(i, COL.REMAIN_AMT))
            strprint = strprint & "|บาท"
         End With
         StrFormat = ">5|^2|<15|^20|<7|^11|^20|<20;"
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call DrawDotLine(mvsp, StrFormat, 4, 4)
         Call DrawDotLine(mvsp, StrFormat, 7, 7)
         remainAmt = remainAmt + StrToDbl(mF125Data.mData.data(i, COL.REMAIN_AMT))
      Next i


      Call .FreeLine

      StrFormat = "<100|;"
      strprint = "          ดังนั้นขอให้เร่งรัดการนำส่งเงินค่าเช่าเครื่องจักรกล ตามยอดคงค้างทั้งสิ้นจำนวน "
      strprint = strprint & Format_Money(CStr(remainAmt))
      If mF125Data.doc_date <> "" Then
         strprint = strprint & " ภายใน " & DateCompare(mF125Data.doc_date, mF125Data.pur_inv_date) & " วัน"
      Else
         strprint = strprint & " ภายใน 5 วัน"
      End If
      strprint = strprint & " นับจากวันที่ได้รับเอกสารฉบับนี้อนึ่ง  " & mF125Data.org_name
      strprint = strprint & " ต้องขออภัย หากท่านได้นำเงินมาชำระก่อนหน้าที่ท่านได้รับเอกสารฉบับนี้เรียบร้อยแล้ว|;"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "0.96|")

    End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintPayDetail")
   err.Raise gErrhandler.LastErrNo, "PrintPayDetail", gErrhandler.LastErrMsg
End Sub
Private Sub PrintSignature(Optional bPrintExaminer As Boolean = False)
On Error GoTo ErrHandle
Dim StrFormat As String
Dim strprint As String
   With mvsp
         
      Call .FreeLine
      Call .FreeLine
      Call .FreeLine
      Call .FreeLine
      
      
      StrFormat = ">40|^40|<20;"

      If bPrintExaminer Then
         strprint = "|ตรวจสอบโดย|"
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call .FreeLine

         strprint = "||"
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call DrawDotLine(mvsp, StrFormat, 2, 2)

         strprint = "|( " & mF125Data.examiner_name & " )|"
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

         strprint = "|" & mF125Data.examiner_pos & "|"
         Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
         Call .FreeLine
         Call .FreeLine
      End If


      strprint = "||"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
      Call DrawDotLine(mvsp, StrFormat, 2, 2)

      strprint = "|( " & mF125Data.signatory_name & " )|"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")

      strprint = "|" & mF125Data.signatory_pos1 & "|"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
      strprint = "|" & mF125Data.signatory_pos2 & "|"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
      strprint = "|" & mF125Data.signatory_pos3 & "|"
      Call .AddTable_MAdj(StrFormat, strprint, pcol, "")
'
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignature")
   err.Raise gErrhandler.LastErrNo, "PrintSignature", gErrhandler.LastErrMsg
End Sub

