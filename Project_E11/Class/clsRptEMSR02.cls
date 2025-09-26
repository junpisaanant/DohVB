VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR02"
Private Const SCREEN_ID = "EMSRB02"
Private Const TITLE_NAME As String = "รายงานสรุปวงเงินจัด"
                                     'E = "ซื้อเครื่องจักรกล"
                                     'P = "ซื้อครุภัณฑ์สำนักงาน"
                                     'S = "จ้าง"

Private Const C_ORIENTATION = orPortrait

Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT As String

Private mParam As New Collection
Private mArray As CgrdArray
Private mExcel As Object
Private mCol() As Long

Private printData As String
Private printFormat As String

Private Enum RepEMSR02
   COL_ORG_CODE
   COL_ORG_NAME
   COL_OTHER
   COL_F122
   COL_TENDER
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

   Set mvsp = RHS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_Previews = False
   
   If mvsp Is Nothing Then GoTo BEFORE_EXIT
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
   
   If mvsp Is Nothing Then Exit Function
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

Private Sub mvsp_EndPage()
On Error GoTo ErrHandle

   Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
  
   With mvsp
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
            
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<20|^60|>20" & VSP_NEW_LINE
      
      .FreeLine

      Dim startY As Double, endY As Double
      
      startY = .currentY
      
      printData = "|" & TITLE_NAME & mParam("PART_TYPE_DESC") & "ที่ดำเนินการแล้ว|"
      Call .AddTable(HEAD_FORMAT, "", printData, mCol())
         
      endY = .currentY
      
      .currentY = startY
      
      .StartTable
         printFormat = "<40|^20|>40" & VSP_NEW_LINE
         printData = "||วันที่พิมพ์: " & GetServerUserDate(True) & VSP_NEW_LINE
         
         Call .AddTable(printFormat, "", printData, mCol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
      .currentY = endY
      
      HEAD_FORMAT = "<10|^80|>10" & VSP_NEW_LINE
      
      printData = "|" & " ประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & "|" & VSP_NEW_LINE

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
            
      Call .AddTable_MAdj("<100|" & VSP_NEW_LINE, printData, mCol, "0.95|0|0|0|0|0")
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim tbdTemp As TableBorderSettings
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      
      .FontBold = False
      .TableBorder = tbAll
      .StartTable
         printData = "รหัส|ศูนย์เครื่องจักรกล|ตกลงราคา|สอบราคา|ประกวดราคา|รวม" & VSP_NEW_LINE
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

   Dim pData() As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim rowCount As Long

   GetData = False
   
   Set mArray = New CgrdArray

   Call mArray.init(RepEMSR02.COL_COUNT)
   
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
   If Not CallService(gSaSc, "E11_RepEMSRB02", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   Call cls.init(gSaSc, ColumnPipe, rowCount, RepEMSR02.COL_COUNT, rcode)

   ReDim pData(0 To RepEMSR02.COL_COUNT) As String
   For i = 0 To rowCount - 1
      Call cls.SetValue(RepEMSR02.COL_ORG_CODE, "ORG_CODE")
      Call cls.SetValue(RepEMSR02.COL_ORG_NAME, "ORG_NAME")
      Call cls.SetValue(RepEMSR02.COL_OTHER, "OTHER_CNT")
      Call cls.SetValue(RepEMSR02.COL_F122, "F122_CNT")
      Call cls.SetValue(RepEMSR02.COL_TENDER, "TENDER_CNT")
      
      pData(RepEMSR02.COL_ORG_CODE) = cls.GetValue(RepEMSR02.COL_ORG_CODE)
      pData(RepEMSR02.COL_ORG_NAME) = cls.GetValue(RepEMSR02.COL_ORG_NAME)
      pData(RepEMSR02.COL_OTHER) = cls.GetValue(RepEMSR02.COL_OTHER)
      pData(RepEMSR02.COL_F122) = cls.GetValue(RepEMSR02.COL_F122)
      pData(RepEMSR02.COL_TENDER) = cls.GetValue(RepEMSR02.COL_TENDER)
      
      mArray.Add pData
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
   Dim j As Long
   Dim dblTextHieght As Double
 
   Dim total As Double
   Dim sumOtherCnt As Double
   Dim sumF122Cnt As Double
   Dim sumTenderCnt As Double
   Dim sumTotal As Double

   With mvsp
   
      COLUMN_FORMAT = "^10|^30|^15|^15|^15|^15" & VSP_NEW_LINE
      DETAIL_FORMAT = "^10|<30|>15|>15|>15|>15" & VSP_NEW_LINE
      DETAIL_FORMAT_AMT = ">10|>!30|>!15|>!15|>!15|>!15" & VSP_NEW_LINE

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
      
      total = 0
      sumOtherCnt = 0
      sumF122Cnt = 0
      sumTenderCnt = 0
      sumTotal = 0
        
      For i = 1 To mArray.ItemCount
         total = 0
         total = total + CDbl(mArray(i, RepEMSR02.COL_OTHER)) + CDbl(mArray(i, RepEMSR02.COL_F122)) + CDbl(mArray(i, RepEMSR02.COL_TENDER))
         printData = SplitOrg(mArray(i, RepEMSR02.COL_ORG_CODE))(1) & "|" & mArray(i, RepEMSR02.COL_ORG_NAME) & "|" & _
                              Format_Money(mArray(i, RepEMSR02.COL_OTHER)) & "|" & Format_Money(mArray(i, RepEMSR02.COL_F122)) & "|" & Format_Money(mArray(i, RepEMSR02.COL_TENDER)) & "|" & _
                              Format_Money(str(total)) & VSP_NEW_LINE
         dblTextHieght = 0
         Call CalTable(mvsp, mCol, DETAIL_FORMAT, printData, dblTextHieght)
         If i = mArray.ItemCount And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
            .NewPage
         End If

         Call .AddTable_MAdj(DETAIL_FORMAT, printData, mCol, "0.95|0|0|0|0|0")

         sumOtherCnt = sumOtherCnt + CDbl(mArray(i, RepEMSR02.COL_OTHER))
         sumF122Cnt = sumF122Cnt + CDbl(mArray(i, RepEMSR02.COL_F122))
         sumTenderCnt = sumTenderCnt + CDbl(mArray(i, RepEMSR02.COL_TENDER))
         sumTotal = sumTotal + total
      Next i
      
      
      printData = "|รวม|" & Format_Money(str(sumOtherCnt)) & "|" & Format_Money(str(sumF122Cnt)) & "|" & Format_Money(str(sumTenderCnt)) & "|" & _
                  Format_Money(str(sumTotal)) & VSP_NEW_LINE
      
      Call CheckNewPage(mvsp, "<100|;", printData, -1 * (.MarginTop))
      
      Dim tblBorder As Long
      
      tblBorder = .TableBorder
      .TableBorder = tbNone
      
      Call .AddTable_MAdj(DETAIL_FORMAT_AMT, printData, mCol, "")
      Call DrawLineHorizonSpecial(mvsp, mCol(), DETAIL_FORMAT, 3, 6)
      
      .TableBorder = tblBorder
         
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
   End With
           
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Sub
