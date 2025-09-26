VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR01"
Private Const SCREEN_ID = "EMSRB01"
Private Const TITLE_NAME As String = "รายงานสรุปการจัด"
                                     'E = "ซื้อเครื่องจักรกล"
                                     'P = "ซื้อครุภัณฑ์สำนักงาน"
                                     'S = "จ้าง"
                                     
Private Const C_ORIENTATION = orLandscape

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

Private Enum RepEMSR01
   COL_ORG_CODE
   COL_F20
   COL_F101
   COL_F109
   COL_F128
   COL_F1281
   COL_TOTAL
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

   If mVSP Is Nothing Then GoTo BEFORE_EXIT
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
      
      HEAD_FORMAT = "<10|^80|>10" & VSP_NEW_LINE
      printData = "| ประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & "|" & VSP_NEW_LINE

      Call .AddTable(HEAD_FORMAT, "", printData, mCol())
      Call .FreeLine
      
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      printData = "เงื่อนไข: ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("DATE_FR") <> "" Then
         If mParam("DATE_TO") <> mParam("DATE_FR") Then
            printData = printData & ", ตั้งแต่วันที่: " & ThaiLongDate(mParam("DATE_FR")) & " -  " & ThaiLongDate(mParam("DATE_TO"))
         Else
            printData = printData & ",  วันที่: " & ThaiLongDate(mParam("DATE_FR"))
         End If
      End If
      
      If mParam("ORG_CODE_FR") <> "" Then
         If mParam("ORG_CODE_FR") <> mParam("ORG_CODE_TO") Then
            printData = printData & " , รหัสศูนย์เครื่องจักรกล " & Format_Org(mParam("ORG_CODE_FR")) & " " & mParam("ORG_NAME_FR") & " ถึง " & Format_Org(mParam("ORG_CODE_TO")) & " " & mParam("ORG_NAME_TO") & "|" & VSP_NEW_LINE
         Else
            printData = printData & " , รหัสศูนย์เครื่องจักรกล " & Format_Org(mParam("ORG_CODE_FR")) & "  " & mParam("ORG_NAME_FR") & "|" & VSP_NEW_LINE
         End If
      Else
        printData = printData & "|" & VSP_NEW_LINE
      End If
            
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
   
   Dim i As Long
   Dim columnName As String
   Dim tbdTemp As TableBorderSettings
   
   columnName = IIf(blnPartTypeS, "จ้าง", "ซื้อ")
   
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      .StartTable
         printData = "รหัสหน่วยงาน|จำนวนใบเบิก|ดำเนินการจัด" & columnName & vbCrLf & "(พ.1-01)|ออกสัญญา" & columnName & IIf(blnPartTypeS, "", "ขาย") & "|ออกใบสั่ง" & columnName & vbCrLf & "(พ.1-28)|ส่งของ / ตรวจรับ|อยู่ระหว่างดำเนินการ|||" & VSP_NEW_LINE
         Call .AddTable_MAdj(COLUMN_FORMAT, printData, mCol(), "")
         printData = "||||||รอดำเนินการจัด" & columnName & "|รอออกใบสั่ง" & columnName & "|รอส่งของ / ตรวจรับ|รวม" & VSP_NEW_LINE
         Call .AddTable_MAdj(COLUMN_FORMAT, printData, mCol(), "")
         Call mVSP.TableCell(4, tcColSpan, 1, 7, 1, 10)
         Call mVSP.TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call mVSP.TableCell(2, tcRowSpan, 1, 2, 2, 2)
         Call mVSP.TableCell(2, tcRowSpan, 1, 3, 2, 3)
         Call mVSP.TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call mVSP.TableCell(2, tcRowSpan, 1, 5, 2, 5)
         Call mVSP.TableCell(2, tcRowSpan, 1, 6, 2, 6)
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

   Call mArray.init(RepEMSR01.COL_COUNT)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_FR", mParam("DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", mParam("DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE", mParam("PART_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E11_RepEMSRB01", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   Call cls.init(gSaSc, ColumnPipe, Rowcount, RepEMSR01.COL_COUNT, rcode)

   ReDim pdata(0 To RepEMSR01.COL_COUNT) As String
   For i = 0 To Rowcount - 1
      Call cls.SetValue(RepEMSR01.COL_ORG_CODE, "ORG_CODE")
      Call cls.SetValue(RepEMSR01.COL_F20, "F20_CNT")
      Call cls.SetValue(RepEMSR01.COL_F101, "F101_CNT")
      Call cls.SetValue(RepEMSR01.COL_F109, "F109_CNT")
      Call cls.SetValue(RepEMSR01.COL_F128, "F128_CNT")
      Call cls.SetValue(RepEMSR01.COL_F1281, "F128_1_CNT")
     
      pdata(RepEMSR01.COL_ORG_CODE) = cls.GetValue(RepEMSR01.COL_ORG_CODE)
      pdata(RepEMSR01.COL_F20) = cls.GetValue(RepEMSR01.COL_F20)
      pdata(RepEMSR01.COL_F101) = cls.GetValue(RepEMSR01.COL_F101)
      pdata(RepEMSR01.COL_F109) = cls.GetValue(RepEMSR01.COL_F109)
      pdata(RepEMSR01.COL_F128) = cls.GetValue(RepEMSR01.COL_F128)
      pdata(RepEMSR01.COL_F1281) = cls.GetValue(RepEMSR01.COL_F1281)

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
   Dim f101_W As Integer
   Dim f128_W As Integer
   Dim f128_1_W As Integer
   
   Dim total As Integer
   Dim sumF101 As Integer
   Dim sumF109 As Integer
   Dim sumF128 As Integer
   Dim sumF128_1 As Integer
   Dim sumF101_W As Integer
   Dim sumF128_W As Integer
   Dim sumF128_1_W As Integer
   Dim sumTotal As Integer
   
   Dim strDetail  As String

   Dim j As Long
   Dim seqCount As Long


   With mVSP
      
      HEAD_FORMAT = "^50|^10|^20|^20" & VSP_NEW_LINE
      COLUMN_FORMAT = "^10|^10|^10|^10|^10|^10|^10|^10|^10|^10" & VSP_NEW_LINE
      DETAIL_FORMAT = "^10|>10|>10|>10|>10|>10|>10|>10|>10|>10" & VSP_NEW_LINE
      DETAIL_FORMAT_AMT = ">10|>10|>10|>10|>10|>10|>10|>10|>10|>10" & VSP_NEW_LINE
      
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
      
      sumF101 = 0
      sumF109 = 0
      sumF128 = 0
      sumF128_1 = 0
      sumF101_W = 0
      sumF128_W = 0
      sumF128_1_W = 0
      sumTotal = 0
      
      For i = 1 To mArray.ItemCount
          total = 0
          f101_W = 0
          f128_W = 0
          f128_1_W = 0
          
          f101_W = CInt(mArray(i, RepEMSR01.COL_F20)) - CInt(mArray(i, RepEMSR01.COL_F101))
          f128_W = CInt(mArray(i, RepEMSR01.COL_F101)) - (CInt(mArray(i, RepEMSR01.COL_F109)) + CInt(mArray(i, RepEMSR01.COL_F128)))
          f128_1_W = (CInt(mArray(i, RepEMSR01.COL_F109)) + CInt(mArray(i, RepEMSR01.COL_F128))) - CInt(mArray(i, RepEMSR01.COL_F1281))
          total = f101_W + f128_W + f128_1_W
          
          strDetail = Format_Org(mArray(i, RepEMSR01.COL_ORG_CODE)) & "|" & mArray(i, RepEMSR01.COL_F20) & "|" & _
                            mArray(i, RepEMSR01.COL_F101) & "|" & mArray(i, RepEMSR01.COL_F109) & "|" & mArray(i, RepEMSR01.COL_F128) & "|" & _
                            mArray(i, RepEMSR01.COL_F1281) & "|" & _
                            str(f101_W) & "|" & str(f128_W) & "|" & str(f128_1_W) & "|" & _
                            str(total) & VSP_NEW_LINE
      
          dblTextHieght = 0
          Call CalTable(mVSP, mCol, DETAIL_FORMAT, strDetail, dblTextHieght)
          If i = mArray.ItemCount And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
             .NewPage
          End If

          Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, mCol, "0.95|0|0|0|0|0|0|0|0|0")
          
          sumF101 = sumF101 + CInt(mArray(i, RepEMSR01.COL_F101))
          sumF109 = sumF109 + CInt(mArray(i, RepEMSR01.COL_F109))
          sumF128 = sumF128 + CInt(mArray(i, RepEMSR01.COL_F128))
          sumF128_1 = sumF128_1 + CInt(mArray(i, RepEMSR01.COL_F1281))
          sumF101_W = sumF101_W + f101_W
          sumF128_W = sumF128_W + f128_W
          sumF128_1_W = sumF128_1_W + f128_1_W
          sumTotal = sumTotal + total

      Next i
         
         
      strDetail = "|รวม|" & str(sumF101) & "|" & str(sumF109) & "|" & str(sumF128) & "|" & _
                  str(sumF128_1) & "|" & str(sumF101_W) & "|" & str(sumF128_W) & "|" & _
                  str(sumF128_1_W) & "|" & str(sumTotal) & VSP_NEW_LINE

      Call CheckNewPage(mVSP, "<100|" & VSP_NEW_LINE, strDetail, -1 * (.MarginTop))
      Dim tblBorder As Long
      tblBorder = .TableBorder
      .TableBorder = tbNone

      Dim totalFmt As String
      totalFmt = ">10|>!10|>!10|>!10|>!10|>!10|>!10|>!10|>!10|>!10" & VSP_NEW_LINE
      Call .AddTable_MAdj(totalFmt, strDetail, mCol, "")
      Call DrawLineHorizonSpecial(mVSP, mCol(), totalFmt, 3, 10)
      .TableBorder = tblBorder
         
      .EndDoc
      
      Call PrintOverlayPageNo(mVSP)
   End With
           
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Sub

