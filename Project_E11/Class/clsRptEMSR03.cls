VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR03"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR03"
Private Const SCREEN_ID = "EMSRB03"
Private Const TITLE_NAME As String = "รายงานทะเบียนใบสั่ง"
                                     'E = "ซื้อเครื่องจักรกล"
                                     'P = "ซื้อครุภัณฑ์สำนักงาน"
                                     'S = "จ้าง"
                                     
Private Const C_ORIENTATION = orLandscape

Private Const DOC_TYPE_F109 = "1"
Private Const DOC_TYPE_F128 = "2"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT As String

Private mParam As New Collection
Private mArray As CgrdArray
Private mExcel As Object
Private mCol() As Long

Private blnPartTypeS As Boolean
Private printData As String
Private printFormat As String

Private mF128NoTmp As String
Private mF128No As String
Private mSumTotalAmt As Double
Private mTotalAmtNoVat As Double
Private mVatRate As Double
Private mVatAmt As Double
Private mVatType As String
Private mDocType As String

Private Enum RepEMSR03
   COL_F128_NO
   COL_F128_DATE
   COL_SUPPLIER_NAME
   COL_ORDER_DETAIL
   COL_QUANTITY
   COL_UNIT_NAME
   COL_TOT_AMOUNT
   COL_TOT_AMOUNT_NOVAT
   COL_VAT_TYPE
   COL_VAT_RATE
   COL_VAT_AMOUNT
   COL_DOC_TYPE
   COL_COUNT
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle

   Call mParam.Add(varItem, strName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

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

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   
   Set mExcel = RHS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_ExcelPrint = False
   
   If mExcel Is Nothing Then GoTo BEFORE_EXIT
   If Not ExcelPrint(errcode) Then GoTo BEFORE_EXIT
   
   clsReport_ExcelPrint = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle

   ExcelPrint = False

   ExcelPrint = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle

   Set mVSP = RHS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_Previews = False
   
   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   If Not Previews(errcode) Then GoTo BEFORE_EXIT
   
   clsReport_Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle

   clsReport_Prints = False
   
   If mVSP Is Nothing Then Exit Function
   If Not Prints(errcode) Then GoTo BEFORE_EXIT
   
   clsReport_Prints = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Previews = False
   
   If mParam("PART_TYPE") = gAppType.App_Part_Type_S Then blnPartTypeS = True
   
   Call GetData(errcode)

   If errcode <> RET_OK And errcode <> RET_DATA_NOT_FOUND Then GoTo BEFORE_EXIT
     
   Call PrintDetail
   
   Previews = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Prints = False
   
   'If Not Operate(errcode) Then GoTo BEFORE_EXIT
   
   Prints = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   Call PrintFooterGlobal(mVSP, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings

   Dim sCon As String
   Dim sConSt As String
   
   With mVSP
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<25|^50|>25" & VSP_NEW_LINE
      
      .FreeLine

      .StartTable
         printData = "|" & TITLE_NAME & mParam("PART_TYPE_DESC")
         printData = printData & "|วันที่พิมพ์: " & GetServerUserDate(True) & VSP_NEW_LINE
         Call .AddTable(HEAD_FORMAT, "", printData, mCol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      sConSt = "เงื่อนไข: "
      
      If mParam("BUDGET_YEAR") <> "" Then
        sCon = sCon & sConSt & "ปีงบประมาณ " & mParam("BUDGET_YEAR")
      End If
      
      If mParam("DATE_FR") <> "" Then
         If sCon = "" Then
            sCon = sCon & sConSt
         Else
            sCon = sCon & ", "
         End If
         If mParam("DATE_TO") <> mParam("DATE_FR") Then
            sCon = sCon & "ตั้งแต่วันที่: " & ThaiLongDate(mParam("DATE_FR")) & " -  " & ThaiLongDate(mParam("DATE_TO"))
         Else
            sCon = sCon & "วันที่: " & ThaiLongDate(mParam("DATE_FR"))
         End If
      End If
      
      If mParam("F128_NO") <> "" Then
        If sCon = "" Then
            sCon = sCon & sConSt
         Else
            sCon = sCon & ", "
         End If
         sCon = sCon & IIf(blnPartTypeS, "ใบสั่งจ้างเลขที่: ", "ใบสั่งซื้อเลขที่: ") & mParam("F128_NO")
      End If
      
      If mParam("SUPPLIER_CODE_FR") <> "" Then
        If sCon = "" Then
            sCon = sCon & sConSt
         Else
            sCon = sCon & ", "
         End If
         
         If mParam("SUPPLIER_CODE_FR") <> mParam("SUPPLIER_CODE_TO") Then
            sCon = sCon & "รหัส" & IIf(blnPartTypeS, "ผู้รับจ้างจาก ", "ผู้จำหน่ายจาก ") & mParam("SUPPLIER_CODE_FR") & " " & mParam("SUPPLIER_NAME_FR") & " ถึง " & mParam("SUPPLIER_CODE_TO") & " " & mParam("SUPPLIER_NAME_TO")
         Else
            sCon = sCon & "รหัส" & IIf(blnPartTypeS, "ผู้รับจ้าง ", "ผู้จำหน่าย ") & mParam("SUPPLIER_CODE_FR") & "  " & mParam("SUPPLIER_NAME_FR")
         End If
      End If
      
      If mParam("ORG_CODE_FR") <> "" Then
         If sCon = "" Then
            sCon = sCon & sConSt
         Else
            sCon = sCon & ", "
         End If
         If mParam("ORG_CODE_FR") <> mParam("ORG_CODE_TO") Then
            sCon = sCon & "รหัสศูนย์เครื่องจักรกล " & Format_Org(mParam("ORG_CODE_FR")) & " " & mParam("ORG_NAME_FR") & " ถึง " & Format_Org(mParam("ORG_CODE_TO")) & " " & mParam("ORG_NAME_TO") & "|" & VSP_NEW_LINE
         Else
            sCon = sCon & "รหัสศูนย์เครื่องจักรกล " & Format_Org(mParam("ORG_CODE_FR")) & "  " & mParam("ORG_NAME_FR") & "|" & VSP_NEW_LINE
         End If
      Else
        If sCon = "" Then sCon = sCon & sConSt
        sCon = sCon & "|" & VSP_NEW_LINE
      End If
      
      printData = sCon
            
      Call .AddTable("<100|" & VSP_NEW_LINE, "", printData, mCol())
      
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
   
   Dim columnName As String
   Dim tbdTemp As TableBorderSettings
   
   columnName = IIf(blnPartTypeS, "นามผู้รับจ้าง", "นามผู้จำหน่าย")
   
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      
      .FontBold = False
      .TableBorder = tbAll
      
      .StartTable
         printData = "ใบสั่ง" & IIf(blnPartTypeS, "จ้าง", "ซื้อ") & "เลขที่|ลงวันที่|" & columnName & "|รายการสิ่งของ|จำนวน|หน่วยนับ|จำนวนเงิน" & VSP_NEW_LINE
         Call .AddTable_MAdj(COLUMN_FORMAT, printData, mCol(), "")
      .EndTable
      
      .TableBorder = tbdTemp
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function SplitOrg(OrgFullCode As String) As String()
On Error GoTo ErrHandle

   Dim sOrg(2) As String
   Dim intLenght As Integer
   Dim tmp As String
   
   tmp = Mid(OrgFullCode, 1, 3)
   sOrg(1) = Mid(OrgFullCode, 1, 3)
   sOrg(2) = Mid(OrgFullCode, 4, 2)
   SplitOrg = sOrg

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Dim pdata() As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim Rowcount As Long

   GetData = False
   
   Set mArray = New CgrdArray

   Call mArray.init(RepEMSR03.COL_COUNT)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_FR", mParam("DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", mParam("DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE_FR", mParam("SUPPLIER_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE_TO", mParam("SUPPLIER_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_NO", mParam("F128_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE", mParam("PART_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E11_RepEMSRB03", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   Call cls.init(gSaSc, ColumnPipe, Rowcount, RepEMSR03.COL_COUNT, rcode)

   ReDim pdata(0 To RepEMSR03.COL_COUNT) As String
   
   Call cls.SetValue(RepEMSR03.COL_F128_NO, "F128_NO")
   Call cls.SetValue(RepEMSR03.COL_F128_DATE, "F128_DATE")
   Call cls.SetValue(RepEMSR03.COL_SUPPLIER_NAME, "SUPPLIER_NAME")
   Call cls.SetValue(RepEMSR03.COL_ORDER_DETAIL, "ORDER_DETAIL")
   Call cls.SetValue(RepEMSR03.COL_QUANTITY, "QUANTITY")
   Call cls.SetValue(RepEMSR03.COL_UNIT_NAME, "UNIT_NAME")
   Call cls.SetValue(RepEMSR03.COL_TOT_AMOUNT, "TOT_AMOUNT")
   Call cls.SetValue(RepEMSR03.COL_TOT_AMOUNT_NOVAT, "TOT_AMOUNT_NOVAT")
   Call cls.SetValue(RepEMSR03.COL_VAT_TYPE, "VAT_TYPE")
   Call cls.SetValue(RepEMSR03.COL_VAT_RATE, "VAT_RATE")
   Call cls.SetValue(RepEMSR03.COL_VAT_AMOUNT, "VAT_AMOUNT")
   Call cls.SetValue(RepEMSR03.COL_DOC_TYPE, "DOC_TYPE")
   
   For i = 0 To Rowcount - 1
      pdata(RepEMSR03.COL_F128_NO) = cls.GetValue(RepEMSR03.COL_F128_NO)
      pdata(RepEMSR03.COL_F128_DATE) = cls.GetValue(RepEMSR03.COL_F128_DATE)
      pdata(RepEMSR03.COL_SUPPLIER_NAME) = cls.GetValue(RepEMSR03.COL_SUPPLIER_NAME)
      pdata(RepEMSR03.COL_ORDER_DETAIL) = cls.GetValue(RepEMSR03.COL_ORDER_DETAIL)
      pdata(RepEMSR03.COL_QUANTITY) = cls.GetValue(RepEMSR03.COL_QUANTITY)
      pdata(RepEMSR03.COL_UNIT_NAME) = cls.GetValue(RepEMSR03.COL_UNIT_NAME)
      pdata(RepEMSR03.COL_TOT_AMOUNT) = cls.GetValue(RepEMSR03.COL_TOT_AMOUNT)
      pdata(RepEMSR03.COL_TOT_AMOUNT_NOVAT) = cls.GetValue(RepEMSR03.COL_TOT_AMOUNT_NOVAT)
      pdata(RepEMSR03.COL_VAT_TYPE) = cls.GetValue(RepEMSR03.COL_VAT_TYPE)
      pdata(RepEMSR03.COL_VAT_RATE) = cls.GetValue(RepEMSR03.COL_VAT_RATE)
      pdata(RepEMSR03.COL_VAT_AMOUNT) = cls.GetValue(RepEMSR03.COL_VAT_AMOUNT)
      pdata(RepEMSR03.COL_DOC_TYPE) = cls.GetValue(RepEMSR03.COL_DOC_TYPE)
      
      mArray.Add pdata
   Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim dblTextHieght As Double
   Dim total As Double
   Dim strDetail  As String

   Dim j As Long
   Dim seqCount As Long
   Dim Row_index As Long

   With mVSP
   
      COLUMN_FORMAT = "^15|^10|^20|^30|^10|^10|^15" & VSP_NEW_LINE
      DETAIL_FORMAT = "<15|^10|<20|<30|>10|<10|>15" & VSP_NEW_LINE
      DETAIL_FORMAT_AMT = "<15|^10|<20|>30|>10|<10|>15" & VSP_NEW_LINE
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      If mArray.ItemCount > 0 Then
         mF128No = mArray(1, RepEMSR03.COL_F128_NO)
         mTotalAmtNoVat = mArray(1, RepEMSR03.COL_TOT_AMOUNT_NOVAT)
         mVatRate = mArray(1, RepEMSR03.COL_VAT_RATE)
         mVatAmt = mArray(1, RepEMSR03.COL_VAT_AMOUNT)
         mVatType = mArray(1, RepEMSR03.COL_VAT_TYPE)
         mDocType = mArray(1, RepEMSR03.COL_DOC_TYPE)
      End If

      For i = 1 To mArray.ItemCount
         If mF128No <> mArray(i, RepEMSR03.COL_F128_NO) Or _
            mDocType <> mArray(i, RepEMSR03.COL_DOC_TYPE) Then
            
            Call Print_Total
            mF128No = mArray(i, RepEMSR03.COL_F128_NO)
            mTotalAmtNoVat = mArray(i, RepEMSR03.COL_TOT_AMOUNT_NOVAT)
            mVatRate = mArray(i, RepEMSR03.COL_VAT_RATE)
            mVatAmt = mArray(i, RepEMSR03.COL_VAT_AMOUNT)
            mVatType = mArray(i, RepEMSR03.COL_VAT_TYPE)
            mDocType = mArray(i, RepEMSR03.COL_DOC_TYPE)
            Row_index = 0
         End If
         
         Row_index = Row_index + 1
                
         'mSumTotalAmt = mSumTotalAmt + CDbl(mArray(i, RepEMSR03.COL_TOT_AMOUNT))
         If Row_index = 1 Then
             mSumTotalAmt = mSumTotalAmt + CDbl(mArray(i, RepEMSR03.COL_TOT_AMOUNT_NOVAT)) + CDbl(mArray(i, RepEMSR03.COL_VAT_AMOUNT))
         End If
         
         If Row_index > 1 Then
            strDetail = "|||" & mArray(i, RepEMSR03.COL_ORDER_DETAIL) & "|" & mArray(i, RepEMSR03.COL_QUANTITY) & "|" & _
                                mArray(i, RepEMSR03.COL_UNIT_NAME) & "|" & Format_Money(mArray(i, RepEMSR03.COL_TOT_AMOUNT))
         Else
            strDetail = mArray(i, RepEMSR03.COL_F128_NO) & "|" & ThaiDate(mArray(i, RepEMSR03.COL_F128_DATE)) & "|" & _
                        mArray(i, RepEMSR03.COL_SUPPLIER_NAME) & "|" & mArray(i, RepEMSR03.COL_ORDER_DETAIL) & "|" & mArray(i, RepEMSR03.COL_QUANTITY) & "|" & _
                        mArray(i, RepEMSR03.COL_UNIT_NAME) & "|" & Format_Money(mArray(i, RepEMSR03.COL_TOT_AMOUNT)) & VSP_NEW_LINE
         End If
                
         dblTextHieght = 0
         Call CalTable(mVSP, mCol, DETAIL_FORMAT, strDetail, dblTextHieght)
         If i = mArray.ItemCount And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
            .NewPage
         End If
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, mCol, "0.95|0|0|0|0|0|0|0|0|0")
         If i = mArray.ItemCount Then
              Call Print_Total
         End If
      Next i
         
      .EndDoc
      
      Call PrintOverlayPageNo(mVSP)
   End With
           
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Total()
On Error GoTo ErrHandle
   Dim tblBorder As Long
   
   With mVSP
   
      .FontBold = True
      
      If mVatType = "Y" Or mVatType = "E" Then
         printData = "|||" & "ราคาไม่รวมภาษี" & "|||" & Format_Money(str(mTotalAmtNoVat)) & VSP_NEW_LINE
         Call .AddTable_MAdj(DETAIL_FORMAT_AMT, printData, mCol, "")
         printData = "|||" & "ภาษี " & mVatRate & " %" & "|||" & Format_Money(str(mVatAmt)) & VSP_NEW_LINE
         Call .AddTable_MAdj(DETAIL_FORMAT_AMT, printData, mCol, "")
      End If
         
      printData = "|||" & "รวมเป็นเงินทั้งสิ้น" & "|||" & Format_Money(str(mSumTotalAmt)) & VSP_NEW_LINE
      
      mSumTotalAmt = 0
      
      Call .AddTable_MAdj(DETAIL_FORMAT_AMT, printData, mCol, "")
      
      .FontBold = False
   
    End With
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_total")
   Err.Raise gErrhandler.LastErrNo, "Print_total", gErrhandler.LastErrMsg
End Sub

