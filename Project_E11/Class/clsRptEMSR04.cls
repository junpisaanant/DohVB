VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR04"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR04"
Private Const SCREEN_ID = "EMSRB04"
Private Const TITLE_NAME As String = "รายงานรายละเอียดงวดการจ่ายเงินค่าจัดซื้อ"
Private Const C_ORIENTATION = orLandscape
Private Const COLOR_SUMMARY = &HE0E0E0

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT As String
Private FOOTER_FORMAT As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim strprint As String
Dim pcol() As Long

Private mF109No As String
Private mSumPrdAmt As Double
Private mSumMinInsAmt As Double
Private mSumTotAmt As Double
Private mSumRecAmt As Double

Private Enum COL
   C_F109_NO
   C_F109_DATE
   C_SUPPLIER_NAME
   C_TOT_F109_AMT
   C_INSUR_PERCENT
   C_PERIOD_NO
   C_PERIOD_AMT
   C_MINUS_INSUR_AMT
   C_TOTAL_AMT
   C_REC_DATE
   C_REC_AMT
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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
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
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strformat As String
   With mVSP
   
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
         strprint = "|" & TITLE_NAME & mParam("PART_TYPE_DESC")
         strprint = strprint & "|วันที่พิมพ์: " & GetServerUserDate(True)
         Call .AddTable(HEAD_FORMAT, "", strprint, pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      
      strprint = "เงื่อนไข: "
      If mParam("F109_NO") <> "" Then
        
        strprint = strprint & " เลขที่สัญญา: " & mParam("F109_NO")
      End If
      
      If mParam("DATE_FR") <> "" Then
         If mParam("F109_NO") <> "" Then
            strprint = strprint & ","
         End If
         
         If mParam("DATE_TO") <> mParam("DATE_FR") Then
            strprint = strprint & " วันที่สัญญาตั้งแต่: " & ThaiLongDate(mParam("DATE_FR")) & " ถึง " & ThaiLongDate(mParam("DATE_TO"))
         Else
            strprint = strprint & "  วันที่สัญญา: " & ThaiLongDate(mParam("DATE_FR"))
         End If
      End If
      
      If mParam("SUPPLIER_CODE_FR") <> "" Then
         If mParam("F109_NO") <> "" Or mParam("DATE_FR") <> "" Then
            strprint = strprint & ","
         End If
         
         If mParam("SUPPLIER_CODE_FR") <> mParam("SUPPLIER_CODE_TO") Then
            strprint = strprint & "  รหัสผู้จำหน่ายจาก " & mParam("SUPPLIER_CODE_FR") & " " & mParam("SUPPLIER_NAME_FR") & " ถึง " & mParam("SUPPLIER_CODE_TO") & " " & mParam("SUPPLIER_NAME_TO") & "|;"
         Else
            strprint = strprint & "  รหัสผู้จำหน่าย " & mParam("SUPPLIER_CODE_FR") & "  " & mParam("SUPPLIER_NAME_FR") & "|;"
         End If
      Else
         strprint = strprint & "|;"
      End If
      
            
      
      Call .AddTable("<100|;", "", strprint, pcol())
      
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
   
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      
      .FontBold = False
      .TableBorder = tbAll
      .StartTable
        strprint = "เลขที่สัญญา|ลงวันที่|ผู้จำหน่าย|จำนวนเงิน" & vbCrLf & "จัดซื้อรวม|ร้อยละเงิน" & vbCrLf & "ประกัน" & vbCrLf & " ผลงาน|" & _
                          "งวดการ" & vbCrLf & "จ่ายเงิน|จำนวนเงิน" & vbCrLf & "ที่ต้องจ่ายตามงวด|" & _
                          "จำนวนเงิน" & vbCrLf & "ประกันผลงาน|จำนวนเงินที่ต้อง" & vbCrLf & "จ่ายสุทธิตามงวด|" & _
                          "วันที่ตรวจรับ|จำนวนเงินที่" & vbCrLf & "ตรวจรับแล้ว|"
                          
        Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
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

   Call mArray.init(COL.C_COUNT)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "F109_DATE_FR", mParam("DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F109_DATE_TO", mParam("DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE_FR", mParam("SUPPLIER_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE_TO", mParam("SUPPLIER_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F109_NO", mParam("F109_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE", mParam("PART_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E11_RepEMSRB04", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode)

   ReDim pdata(0 To COL.C_COUNT) As String
   For i = 0 To Rowcount - 1
   
   
     Call cls.SetValue(COL.C_F109_NO, "F109_NO")
     Call cls.SetValue(COL.C_F109_DATE, "F109_DATE")
     Call cls.SetValue(COL.C_SUPPLIER_NAME, "SUPPLIER_NAME")
     Call cls.SetValue(COL.C_TOT_F109_AMT, "TOT_F109_AMT")
     Call cls.SetValue(COL.C_INSUR_PERCENT, "INSUR_PERCENT")
     Call cls.SetValue(COL.C_PERIOD_NO, "PERIOD_NO")
     Call cls.SetValue(COL.C_PERIOD_AMT, "PERIOD_AMT")
     Call cls.SetValue(COL.C_MINUS_INSUR_AMT, "MINUS_INSUR_AMT")
     Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
     Call cls.SetValue(COL.C_REC_DATE, "REC_DATE")
     Call cls.SetValue(COL.C_REC_AMT, "REC_AMT")
    
      
      pdata(COL.C_F109_NO) = cls.GetValue(COL.C_F109_NO)
      pdata(COL.C_F109_DATE) = cls.GetValue(COL.C_F109_DATE)
      pdata(COL.C_SUPPLIER_NAME) = cls.GetValue(COL.C_SUPPLIER_NAME)
      pdata(COL.C_TOT_F109_AMT) = cls.GetValue(COL.C_TOT_F109_AMT)
      pdata(COL.C_INSUR_PERCENT) = cls.GetValue(COL.C_INSUR_PERCENT)
      pdata(COL.C_PERIOD_NO) = cls.GetValue(COL.C_PERIOD_NO)
      pdata(COL.C_PERIOD_AMT) = cls.GetValue(COL.C_PERIOD_AMT)
      pdata(COL.C_MINUS_INSUR_AMT) = cls.GetValue(COL.C_MINUS_INSUR_AMT)
      pdata(COL.C_TOTAL_AMT) = cls.GetValue(COL.C_TOTAL_AMT)
      pdata(COL.C_REC_DATE) = cls.GetValue(COL.C_REC_DATE)
      pdata(COL.C_REC_AMT) = cls.GetValue(COL.C_REC_AMT)
      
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
   Dim dblTotTextHieght As Double
   Dim total As Double
   Dim strDetail  As String

   Dim j As Long
   Dim seqCount As Long
   Dim Rowcount As Long

    With mVSP
     COLUMN_FORMAT = "^25|^15|^30|^20|^15|^10|^20|^20|^20|^15|^20;"
      DETAIL_FORMAT = "<25|^15|<30|>20|^15|^10|>20|>20|>20|^15|>20;"
      DETAIL_FORMAT_AMT = ">25|^15|<30|>20|>15|^10|>20|>20|>20|^15|>20;"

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

      If mArray.ItemCount > 0 Then
            mF109No = mArray(1, COL.C_F109_NO)
      End If

         For i = 1 To mArray.ItemCount
         
            If mF109No <> mArray(i, COL.C_F109_NO) Then
                Call MergRow(Rowcount)
                 .EndTable
                Call Print_Total
                mF109No = mArray(i, COL.C_F109_NO)
                Rowcount = 0
                dblTotTextHieght = 0
           End If
           
                Rowcount = Rowcount + 1
                mSumPrdAmt = mSumPrdAmt + CDbl(mArray(i, COL.C_PERIOD_AMT))
                mSumMinInsAmt = mSumMinInsAmt + CDbl(mArray(i, COL.C_MINUS_INSUR_AMT))
                mSumTotAmt = mSumTotAmt + CDbl(mArray(i, COL.C_TOTAL_AMT))
                mSumRecAmt = mSumRecAmt + CDbl(mArray(i, COL.C_REC_AMT))
                
                If Rowcount > 1 Then
                    strDetail = "|||||" & mArray(i, COL.C_PERIOD_NO) & "|" & Format_Money(mArray(i, COL.C_PERIOD_AMT)) & "|" & _
                                   Format_Money(mArray(i, COL.C_MINUS_INSUR_AMT)) & "|" & Format_Money(mArray(i, COL.C_TOTAL_AMT)) & "|" & _
                                   ThaiDate(mArray(i, COL.C_REC_DATE)) & "|" & Format_Money(mArray(i, COL.C_REC_AMT)) & "|"
                Else
                    strDetail = mArray(i, COL.C_F109_NO) & "|" & ThaiDate(mArray(i, COL.C_F109_DATE)) & "|" & mArray(i, COL.C_SUPPLIER_NAME) & "|" & _
                                   Format_Money(mArray(i, COL.C_TOT_F109_AMT)) & "|" & mArray(i, COL.C_INSUR_PERCENT) & "|" & mArray(i, COL.C_PERIOD_NO) & "|" & Format_Money(mArray(i, COL.C_PERIOD_AMT)) & "|" & _
                                   Format_Money(mArray(i, COL.C_MINUS_INSUR_AMT)) & "|" & Format_Money(mArray(i, COL.C_TOTAL_AMT)) & "|" & _
                                   ThaiDate(mArray(i, COL.C_REC_DATE)) & "|" & Format_Money(mArray(i, COL.C_REC_AMT)) & "|"
                End If

            dblTextHieght = 0
            Call CalTable(mVSP, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
            dblTotTextHieght = dblTotTextHieght + dblTextHieght
            
            If Rowcount = 1 Then
               dblTotTextHieght = dblTotTextHieght + dblTextHieght
                .StartTable
            End If
            
'            If i = mArray.ItemCount And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
'
'               .NewPage
'
'            End If
            
            If Not CheckNotExceedPage(mVSP, dblTotTextHieght) Then
               Call MergRow(Rowcount - 1)
               .EndTable
               .NewPage
               dblTotTextHieght = 0
               Rowcount = 1
               .StartTable
            End If
            
                Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0.95|0|0|0|0|0|0|0|0|0|0")
                   If i = mArray.ItemCount Then ' last record
                        Call MergRow(Rowcount)
                        .EndTable
                        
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
Dim strTotal As String
Dim tblBorder As Long
Dim color As String
    With mVSP
            
'         tblBorder = .TableBorder
'         .TableBorder = tbNone
         .StartTable
         .FontBold = True
            strTotal = "รวมทั้งสิ้น||||||" & Format_Money(str(mSumPrdAmt)) & "|" & _
            Format_Money(str(mSumMinInsAmt)) & "|" & Format_Money(str(mSumTotAmt)) & "||" & Format_Money(str(mSumRecAmt)) & "|"
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strTotal, pcol, "")
            Call .TableCell(COLOR_SUMMARY, tcBackColor, 1, 1, 1, 11)
            Call .TableCell(6, tcColSpan, 1, 1, 1, 6)
            mSumPrdAmt = 0
            mSumMinInsAmt = 0
            mSumTotAmt = 0
            mSumRecAmt = 0
        .EndTable
        .FontBold = False
'        .TableBorder = tblBorder
    
    End With
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_total")
   Err.Raise gErrhandler.LastErrNo, "Print_total", gErrhandler.LastErrMsg
End Sub

Private Sub MergRow(Rowcount As Long)
On Error GoTo ErrHandle
Dim strTotal As String
Dim tblBorder As Long
    With mVSP
            
        Call .TableCell(Rowcount, tcRowSpan, 1, 1, Rowcount, 1)
        Call .TableCell(Rowcount, tcRowSpan, 1, 2, Rowcount, 2)
        Call .TableCell(Rowcount, tcRowSpan, 1, 3, Rowcount, 3)
        Call .TableCell(Rowcount, tcRowSpan, 1, 4, Rowcount, 4)
        Call .TableCell(Rowcount, tcRowSpan, 1, 5, Rowcount, 5)
    
    End With
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MergRow")
   Err.Raise gErrhandler.LastErrNo, "Print_total", gErrhandler.LastErrMsg
End Sub


