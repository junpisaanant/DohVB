VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR05"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR05"
Private Const SCREEN_ID = "EMSRB05"
Private Const TITLE_NAME As String = "รายงานสรุปสัญญาซื้อขาย"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim strPrint As String
Dim pcol() As Long


Private Enum COL
   C_F109_NO
   C_F109_DATE
   C_F101_NO
   C_F101_DATE
   C_PROCURE_METHOD
   C_SUPPLIER_NAME
   C_TOTAL_AMT
   C_DETAIL
   C_STATUS
   C_COUNT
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
'Set mcgrdArray = RHS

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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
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

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Call GetData(errcode)

   If errcode = RET_OK Or errcode = RET_DATA_NOT_FOUND Then
     Call PrintDetail
     Previews = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function


Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(errcode)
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
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<20|^60|>20;"
      .FreeLine

      .StartTable
         strPrint = "|" & TITLE_NAME & mParam("PART_TYPE_DESC")
         strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
         Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      
      strPrint = "เงื่อนไข: "
      If mParam("F109_NO") <> "" Then
        
        strPrint = strPrint & " เลขที่สัญญา: " & mParam("F109_NO")
      End If
      
      If mParam("DATE_FR") <> "" Then
         If mParam("F109_NO") <> "" Then
            strPrint = strPrint & ","
         End If
         
         If mParam("DATE_TO") <> mParam("DATE_FR") Then
            strPrint = strPrint & " วันที่สัญญาตั้งแต่: " & ThaiLongDate(mParam("DATE_FR")) & " ถึง " & ThaiLongDate(mParam("DATE_TO"))
         Else
            strPrint = strPrint & "  วันที่สัญญา: " & ThaiLongDate(mParam("DATE_FR"))
         End If
      End If
      
      If mParam("SUPPLIER_CODE_FR") <> "" Then
         If mParam("F109_NO") <> "" Or mParam("DATE_FR") <> "" Then
            strPrint = strPrint & ","
         End If
         
         If mParam("SUPPLIER_CODE_FR") <> mParam("SUPPLIER_CODE_TO") Then
            strPrint = strPrint & "  รหัสผู้จำหน่ายจาก " & mParam("SUPPLIER_CODE_FR") & " " & mParam("SUPPLIER_NAME_FR") & " ถึง " & mParam("SUPPLIER_CODE_TO") & " " & mParam("SUPPLIER_NAME_TO") & "|;"
         Else
            strPrint = strPrint & "  รหัสผู้จำหน่าย " & mParam("SUPPLIER_CODE_FR") & "  " & mParam("SUPPLIER_NAME_FR") & "|;"
         End If
      Else
         strPrint = strPrint & "|;"
      End If
      
            
      
      Call .AddTable("<100|;", "", strPrint, pcol())
      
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


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings

Dim sTableHead As String

Dim dblTmpCurY As Double
Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      
      .FontBold = False
      .TableBorder = tbAll
      .StartTable
      
        strPrint = "เลขที่สัญญา|วันที่สัญญา|อ้างอิง พ.1-01 เลขที่|ลงวันที่|ซื้อโดยวิธี|ผู้จำหน่าย|จำนวนเงิน|รายละเอียด|สถานะ|"
                          
        Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol(), "")
      .EndTable
      .TableBorder = tbdTemp
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim cls As clsPipeData
Dim RowCount As Long

GetData = False
   
   Set mArray = New CgrdArray

   Call mArray.init(COL.C_COUNT)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "F109_DATE_FR", mParam("DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F109_DATE_TO", mParam("DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE_FR", mParam("SUPPLIER_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE_TO", mParam("SUPPLIER_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F109_NO", mParam("F109_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE", mParam("PART_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E11_RepEMSRB05", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)

   ReDim pData(0 To COL.C_COUNT) As String
   For i = 0 To RowCount - 1
   
     Call cls.SetValue(COL.C_F109_NO, "F109_NO")
     Call cls.SetValue(COL.C_F109_DATE, "F109_DATE")
     Call cls.SetValue(COL.C_F101_NO, "F101_NO")
     Call cls.SetValue(COL.C_F101_DATE, "F101_DATE")
     Call cls.SetValue(COL.C_PROCURE_METHOD, "PROCURE_METHOD")
     Call cls.SetValue(COL.C_SUPPLIER_NAME, "SUPPLIER_NAME")
     Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
     Call cls.SetValue(COL.C_DETAIL, "DETAIL")
     Call cls.SetValue(COL.C_STATUS, "STATUS")
     
      
      pData(COL.C_F109_NO) = cls.GetValue(COL.C_F109_NO)
      pData(COL.C_F109_DATE) = cls.GetValue(COL.C_F109_DATE)
      pData(COL.C_F101_NO) = cls.GetValue(COL.C_F101_NO)
      pData(COL.C_F101_DATE) = cls.GetValue(COL.C_F101_DATE)
      pData(COL.C_PROCURE_METHOD) = cls.GetValue(COL.C_PROCURE_METHOD)
      pData(COL.C_SUPPLIER_NAME) = cls.GetValue(COL.C_SUPPLIER_NAME)
      pData(COL.C_TOTAL_AMT) = cls.GetValue(COL.C_TOTAL_AMT)
      pData(COL.C_DETAIL) = cls.GetValue(COL.C_DETAIL)
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      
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
   Dim dblTextHieght As Double
   Dim total As Double
   Dim strDetail  As String

   Dim j As Long
   Dim seqCount As Long

    With mvsp
     COLUMN_FORMAT = "^25|^15|^25|^15|^25|^30|^25|^30|^20;"
      DETAIL_FORMAT = "<25|^15|<25|^15|<25|<30|>25|<30|<20;"

      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 100
      .MarginRight = G_MARGINRIGHT - 100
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


         For i = 1 To mArray.ItemCount

            strDetail = mArray(i, COL.C_F109_NO) & "|" & ThaiDate(mArray(i, COL.C_F109_DATE)) & "|" & mArray(i, COL.C_F101_NO) & "|" & ThaiDate(mArray(i, COL.C_F101_DATE)) & "|" & _
                           mArray(i, COL.C_PROCURE_METHOD) & "|" & mArray(i, COL.C_SUPPLIER_NAME) & "|" & _
                           Format_Money(mArray(i, COL.C_TOTAL_AMT)) & "|" & mArray(i, COL.C_DETAIL) & "|" & mArray(i, COL.C_STATUS) & "|"

            dblTextHieght = 0
            Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
            
            If i = mArray.ItemCount And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0.95|0|0|0|0|0|0|0|0.95")
         Next i
         
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
      End With
           

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Sub



