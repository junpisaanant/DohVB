VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR320"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR320"
Private Const SCREEN_ID = "ACCR320"
Private Const TITLE_NAME = "รายงานค่าใช้จ่ายเบิกตามฎีกา"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT2 As String '= "^!10|^!50|<!20|^!20;"
Private SUMMARY_FORMAT As String
Private SUMMARY_FORMAT2 As String

Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private sLAST_DATE As String
Dim sBUDGET_YEAR As String
Dim sSTART_BUDGET_YEAR As String

Dim isLastPage As Boolean

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String
Dim tmpFormat As String
Private changeHead As Boolean

Private Enum COL
   BUDGET_YEAR
   START_BUDGET_DATE
   RECORD_COUNT
   acc_code
   ACC_NAME
   GFMIS_ACC_CODE
   GFMIS_ACC_NAME
   MONTH10
   MONTH11
   MONTH12
   MONTH01
   MONTH02
   MONTH03
   MONTH04
   MONTH05
   MONTH06
   MONTH07
   MONTH08
   MONTH09
   TOTAL_AMT
   count
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mCArray = Nothing
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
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
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

'   Set mcgrdArray = New CgrdArray
       
     Call GetData(errCode)
   If errCode = RET_OK Or errCode = RET_DATA_NOT_FOUND Then
      Call PrintDetail
      Previews = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim Rowcount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CON_DATE", DateDMY2YMD(mParam("CON_DATE"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR320", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

  'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.acc_code, "ACC_CODE")
   Call cls.SetValue(COL.ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
   Call cls.SetValue(COL.GFMIS_ACC_NAME, "GFMIS_ACC_NAME")
   Call cls.SetValue(COL.MONTH01, "MONTH01")
   Call cls.SetValue(COL.MONTH02, "MONTH02")
   Call cls.SetValue(COL.MONTH03, "MONTH03")
   Call cls.SetValue(COL.MONTH04, "MONTH04")
   Call cls.SetValue(COL.MONTH05, "MONTH05")
   Call cls.SetValue(COL.MONTH06, "MONTH06")
   Call cls.SetValue(COL.MONTH07, "MONTH07")
   Call cls.SetValue(COL.MONTH08, "MONTH08")
   Call cls.SetValue(COL.MONTH09, "MONTH09")
   Call cls.SetValue(COL.MONTH10, "MONTH10")
   Call cls.SetValue(COL.MONTH11, "MONTH11")
   Call cls.SetValue(COL.MONTH12, "MONTH12")
   Call cls.SetValue(COL.TOTAL_AMT, "TOTAL_AMT")


   'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.acc_code) = cls.GetValue(COL.acc_code)
      pData(COL.ACC_NAME) = cls.GetValue(COL.ACC_NAME)
      pData(COL.GFMIS_ACC_CODE) = cls.GetValue(COL.GFMIS_ACC_CODE)
      pData(COL.GFMIS_ACC_NAME) = cls.GetValue(COL.GFMIS_ACC_NAME)
      pData(COL.TOTAL_AMT) = cls.GetValue(COL.TOTAL_AMT)
      pData(COL.MONTH01) = cls.GetValue(COL.MONTH01)
      pData(COL.MONTH02) = cls.GetValue(COL.MONTH02)
      pData(COL.MONTH03) = cls.GetValue(COL.MONTH03)
      pData(COL.MONTH04) = cls.GetValue(COL.MONTH04)
      pData(COL.MONTH05) = cls.GetValue(COL.MONTH05)
      pData(COL.MONTH06) = cls.GetValue(COL.MONTH06)
      pData(COL.MONTH07) = cls.GetValue(COL.MONTH07)
      pData(COL.MONTH08) = cls.GetValue(COL.MONTH08)
      pData(COL.MONTH09) = cls.GetValue(COL.MONTH09)
      pData(COL.MONTH10) = cls.GetValue(COL.MONTH10)
      pData(COL.MONTH11) = cls.GetValue(COL.MONTH11)
      pData(COL.MONTH12) = cls.GetValue(COL.MONTH12)
      mCArray.Add pData
   Next i
   
   sBUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   sSTART_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "START_BUDGET_YEAR")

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
   Dim pic As IPictureDisp
   Dim i As Long
   Dim strprint As String
   Dim strprint2 As String
   Dim pcol() As Long
   Dim tmpBGtype As String
   Dim strDate As String
   Dim sum(0 To 6) As Double
   Dim oldReqname As String
   Dim count As Long
   
   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^8|^12|^8|^12|^10|^10|^10|^10|^10|^10;"
   DETAIL_FORMAT = "^8|<12|^8|<12|>10|>10|>10|>10|>10|>10;"
   COLUMN_FORMAT2 = "^8|^12|^8|^12|^8|^8|^8|^8|^8|^8|^12;"
   DETAIL_FORMAT2 = "^8|<12|^8|<12|>8|>8|>8|>8|>8|>8|>12;"
   SUMMARY_FORMAT = "^0|^0|^0|>40|>10|>10|>10|>10|>10|>10;"    '">40|>10|>10|>10|>10|>10|>10;"
   SUMMARY_FORMAT2 = "^0|^0|^0|>40|>8|>8|>8|>8|>8|>8|>12;"        '">40|>8|>8|>8|>8|>8|>8|>12;"
   changeHead = False
   
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      tmpFormat = COLUMN_FORMAT
      strprint = "รหัสบัญชีย่อย|รายการ|รหัสบัญชี GFMIS|ชื่อบัญชี GFMIS|ต.ค." & Right$(str(val( _
              sBUDGET_YEAR) - 1), 2) & "|พ.ย." & Right$(str(val(sBUDGET_YEAR) - 1), 2) & "|ธ.ค." _
              & Right$(str(val(sBUDGET_YEAR) - 1), 2) & "|ม.ค." & Mid(sBUDGET_YEAR, 3, 4) & _
              "|ก.พ." & Mid(sBUDGET_YEAR, 3, 4) & "|มี.ค." & Mid(sBUDGET_YEAR, 3, 4)
      tmphead = strprint
      
      '/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      count = 1
      
      For i = 1 To mCArray.ItemCount
         strprint = mCArray(i, COL.acc_code) & "|" & mCArray(i, COL.ACC_NAME) & "|" & mCArray(i, _
                 COL.GFMIS_ACC_CODE) & "|" & mCArray(i, COL.GFMIS_ACC_NAME) & "|" & Format_Number( _
                 mCArray(i, COL.MONTH10)) & "|" & Format_Number(mCArray(i, COL.MONTH11)) & "|" & _
                 Format_Number(mCArray(i, COL.MONTH12)) & "|" & Format_Number(mCArray(i, _
                 COL.MONTH01)) & "|" & Format_Number(mCArray(i, COL.MONTH02)) & "|" & _
                 Format_Number(mCArray(i, COL.MONTH03)) & "|;"
         Call .AddTable_MAdj(DETAIL_FORMAT, "" & strprint, pcol(), "")
         sum(0) = sum(0) + mCArray(i, COL.MONTH10)
         sum(1) = sum(1) + mCArray(i, COL.MONTH11)
         sum(2) = sum(2) + mCArray(i, COL.MONTH12)
         sum(3) = sum(3) + mCArray(i, COL.MONTH01)
         sum(4) = sum(4) + mCArray(i, COL.MONTH02)
         sum(5) = sum(5) + mCArray(i, COL.MONTH03)
      Next i
        
      strprint = "|||รวมงบดำเนินงานและบุคลากร|" & Format_Number(sum(0)) & "|" & _
              Format_Number(sum(1)) & "|" & Format_Number(sum(2)) & "|" & Format_Number(sum(3)) & "|" & _
              Format_Number(sum(4)) & "|" & Format_Number(sum(5)) & "|;"
      Call .AddTable_MAdj(SUMMARY_FORMAT, "" & strprint, pcol(), "")
      
      For i = 0 To 6
         sum(i) = 0
      Next i
         
      changeHead = True
      tmpFormat = COLUMN_FORMAT2
      strprint = "รหัสบัญชีย่อย|รายการ|รหัสบัญชี GFMIS|ชื่อบัญชี GFMIS|เม.ย." & Mid(sBUDGET_YEAR, _
              3, 4) & "|พ.ค." & Mid(sBUDGET_YEAR, 3, 4) & "|มิ.ย." & Mid(sBUDGET_YEAR, 3, 4) & _
              "|ก.ค." & Mid(sBUDGET_YEAR, 3, 4) & "|ส.ค." & Mid(sBUDGET_YEAR, 3, 4) & "|ก.ย." & _
              Mid(sBUDGET_YEAR, 3, 4) & "|รวม"
      tmphead = strprint
      .NewPage
         
      For i = 1 To mCArray.ItemCount
         strprint = mCArray(i, COL.acc_code) & "|" & mCArray(i, COL.ACC_NAME) & "|" & mCArray(i, _
                 COL.GFMIS_ACC_CODE) & "|" & mCArray(i, COL.GFMIS_ACC_NAME) & "|" & Format_Number( _
                 mCArray(i, COL.MONTH04)) & "|" & Format_Number(mCArray(i, COL.MONTH05)) & "|" & _
                 Format_Number(mCArray(i, COL.MONTH06)) & "|" & Format_Number(mCArray(i, _
                 COL.MONTH07)) & "|" & Format_Number(mCArray(i, COL.MONTH08)) & "|" & _
                 Format_Number(mCArray(i, COL.MONTH09)) & "|" & Format_Number(mCArray(i, _
                 COL.TOTAL_AMT)) & "|;"
         Call .AddTable_MAdj(DETAIL_FORMAT2, "" & strprint, pcol(), "")
         sum(0) = sum(0) + mCArray(i, COL.MONTH04)
         sum(1) = sum(1) + mCArray(i, COL.MONTH05)
         sum(2) = sum(2) + mCArray(i, COL.MONTH06)
         sum(3) = sum(3) + mCArray(i, COL.MONTH07)
         sum(4) = sum(4) + mCArray(i, COL.MONTH08)
         sum(5) = sum(5) + mCArray(i, COL.MONTH09)
         sum(6) = sum(6) + mCArray(i, COL.TOTAL_AMT)
      Next i
        
      strprint = "|||รวมงบดำเนินงานและบุคลากร|" & Format_Number(sum(0)) & _
              "|" & Format_Number(sum(1)) & _
              "|" & Format_Number(sum(2)) & "|" & Format_Number(sum(3)) & _
              "|" & Format_Number(sum(4)) & "|" & Format_Number(sum(5)) & _
              "|" & Format_Number(sum(6)) & _
              "|;"
      Call .AddTable_MAdj(SUMMARY_FORMAT2, "" & strprint, pcol(), "")
         
      isLastPage = True
      
      .EndDoc
      Call PrintOverlayPageNo(mvsp)
      
      '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_EndPage()
   mvsp.CancelPrintFile = Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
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
   Dim tmdStr As String
   Dim sDate As Double
   
   With mvsp
      If .CurrentPage <> 1 Then
         If changeHead = True Then
            .CancelPrintFile = False
         Else
            .CancelPrintFile = True
         End If
      End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
     

      sDate = CDbl(GetBudgetYear(ThaiDate(DateDMY2YMD(mParam("CON_DATE")))))


      Call .AddTable("^100|;", "", "รายงานค่าใช้จ่ายเบิกตามฎีกา ประจำปีงบประมาณ " & sBUDGET_YEAR & "|;", pcol())
      tmdStr = "|ณ วันที่ " & "1 ตุลาคม " & (sDate - 1) & " - " & ThaiLongDate(DateDMY2YMD(mParam("CON_DATE"))) & "|วันที่พิมพ์ : " & GetServerUserDate(True) & "|;"
      .StartTable
         Call .AddTable("^26|^48|>26|;", "", tmdStr, pcol())


         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine

      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      .CancelPrintFile = False
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
   On Error GoTo ErrHandle

   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim strprint  As String
   Dim sTableHead As String

   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   Call mvsp.AddTable(tmpFormat, "", tmphead, pcol())

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

