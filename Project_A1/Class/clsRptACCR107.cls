VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR107"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR107"
Private Const SCREEN_ID = "ACCR107"
Private Const TITLE_NAME = "รายงานแผนการใช้จ่ายเงินนอกงบประมาณประเภททุนหมุนเวียนที่ขอประมาณการรายจ่ายกับกระทรวงการคลัง"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"

Private mCArray As CgrdArray
Private mCArray_Detail As CgrdArray
Private mCArray_Tranf As CgrdArray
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
Private pCol() As Long
Private mCollection As Collection
Private mCollection2 As Collection
Dim stmp As String
Dim tmpArray As CgrdArray
Dim tmpArray2 As CgrdArray

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer
Dim blnNextPeriod As Boolean

Dim NotHaveData As Boolean
Private isLastPage As Boolean

Private Enum COL
REPORTER_NAME
REPORTER_POS
REPORTER_ORG
REPORTER_DIV
REPORTER_TEL
REPORTER_FAX
Cnt
count
End Enum

Private Enum col_det
ORDER_NO
GROUP_TYPE
BUDGET_TYPE
BUDGET_TYPE_NAME
ACC_GROUP_NAME
MONTH10_AMT
MONTH11_AMT
MONTH12_AMT
MONTH01_AMT
MONTH02_AMT
MONTH03_AMT
MONTH04_AMT
MONTH05_AMT
MONTH06_AMT
MONTH07_AMT
MONTH08_AMT
MONTH09_AMT
TRI_1
TRI_2
TRI_3
TRI_4
TOTAL_AMT
STYLE_ID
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

'   Set mcgrdArray = New CgrdArray
       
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
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim Rowcount As Long
Dim rowCount2 As Long

GetData = False
NotHaveData = True

   
   Set mCArray_Detail = New CgrdArray
   Set mCArray_Tranf = New CgrdArray
   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Call mCArray_Detail.init(col_det.count)
   Set cls = New clsPipeData
   Set mCollection = New Collection
   Set mCollection2 = New Collection
   Set tmpArray2 = New CgrdArray
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR107", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

 'Check data


 If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   Call cls.init(gSaSc, RowPipe, Rowcount, COL.count, rcode)
   
   For i = 0 To Rowcount - 1
   ReDim pData(COL.count) As String
   ReDim pData(0 To COL.count) As String
   Call cls.SetValue(i, "HEADER_DAT")
   
       pData(COL.REPORTER_NAME) = cls.GetValue(i)
       pData(COL.REPORTER_POS) = cls.GetValue(i)
       pData(COL.REPORTER_ORG) = cls.GetValue(i)
       pData(COL.REPORTER_DIV) = cls.GetValue(i)
       pData(COL.REPORTER_TEL) = cls.GetValue(i)
       pData(COL.REPORTER_FAX) = cls.GetValue(i)

       mCArray.Add pData
       
       
       ReDim pData(col_det.count) As String
       ReDim pData(0 To col_det.count) As String
         rowCount2 = val(SASDGetValue(gSaSc, rcode, " DETAIL_ROW_COUNT[" & i & "]"))
       Call cls2.init(gSaSc, columnpipe, rowCount2, col_det.count, rcode)



      Call cls2.SetValue(col_det.ORDER_NO, "ORDER_NO[" & i & "]")
      Call cls2.SetValue(col_det.GROUP_TYPE, "GROUP_TYPE[" & i & "]")
      Call cls2.SetValue(col_det.BUDGET_TYPE, "BUDGET_TYPE[" & i & "]")
      Call cls2.SetValue(col_det.BUDGET_TYPE_NAME, "BUDGET_TYPE_NAME[" & i & "]")
      Call cls2.SetValue(col_det.ACC_GROUP_NAME, "ACC_GROUP_NAME[" & i & "]")
      Call cls2.SetValue(col_det.STYLE_ID, "STYLE_ID[" & i & "]")
      
      Call cls2.SetValue(col_det.MONTH01_AMT, "MONTH10_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH02_AMT, "MONTH11_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH03_AMT, "MONTH12_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH04_AMT, "MONTH01_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH05_AMT, "MONTH02_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH06_AMT, "MONTH03_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH07_AMT, "MONTH04_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH08_AMT, "MONTH05_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH09_AMT, "MONTH06_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH10_AMT, "MONTH07_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH11_AMT, "MONTH08_AMT[" & i & "]")
      Call cls2.SetValue(col_det.MONTH12_AMT, "MONTH09_AMT[" & i & "]")
      
      Call cls2.SetValue(col_det.TRI_1, "TRI_1[" & i & "]")
      Call cls2.SetValue(col_det.TRI_2, "TRI_2[" & i & "]")
      Call cls2.SetValue(col_det.TRI_3, "TRI_3[" & i & "]")
      Call cls2.SetValue(col_det.TRI_4, "TRI_4[" & i & "]")
      Call cls2.SetValue(col_det.TOTAL_AMT, "TOTAL_AMT[" & i & "]")
      

       Set tmpArray = New CgrdArray
       Call tmpArray.init(col_det.count)

       Set tmpArray2 = New CgrdArray
       Call tmpArray2.init(col_det.count)

       For j = 0 To rowCount2 - 1

            pData(col_det.ORDER_NO) = cls2.GetValue(col_det.ORDER_NO)
            pData(col_det.GROUP_TYPE) = cls2.GetValue(col_det.GROUP_TYPE)
            pData(col_det.BUDGET_TYPE) = cls2.GetValue(col_det.BUDGET_TYPE)
            pData(col_det.BUDGET_TYPE_NAME) = cls2.GetValue(col_det.BUDGET_TYPE_NAME)
            pData(col_det.ACC_GROUP_NAME) = cls2.GetValue(col_det.ACC_GROUP_NAME)
            pData(col_det.STYLE_ID) = cls2.GetValue(col_det.STYLE_ID)
                        
            pData(col_det.MONTH01_AMT) = cls2.GetValue(col_det.MONTH01_AMT)
            pData(col_det.MONTH02_AMT) = cls2.GetValue(col_det.MONTH02_AMT)
            pData(col_det.MONTH03_AMT) = cls2.GetValue(col_det.MONTH03_AMT)
            pData(col_det.MONTH04_AMT) = cls2.GetValue(col_det.MONTH04_AMT)
            pData(col_det.MONTH05_AMT) = cls2.GetValue(col_det.MONTH05_AMT)
            pData(col_det.MONTH06_AMT) = cls2.GetValue(col_det.MONTH06_AMT)
            pData(col_det.MONTH07_AMT) = cls2.GetValue(col_det.MONTH07_AMT)
            pData(col_det.MONTH08_AMT) = cls2.GetValue(col_det.MONTH08_AMT)
            pData(col_det.MONTH09_AMT) = cls2.GetValue(col_det.MONTH09_AMT)
            pData(col_det.MONTH10_AMT) = cls2.GetValue(col_det.MONTH10_AMT)
            pData(col_det.MONTH11_AMT) = cls2.GetValue(col_det.MONTH11_AMT)
            pData(col_det.MONTH12_AMT) = cls2.GetValue(col_det.MONTH12_AMT)
            
            pData(col_det.TRI_1) = cls2.GetValue(col_det.TRI_1)
            pData(col_det.TRI_2) = cls2.GetValue(col_det.TRI_2)
            pData(col_det.TRI_3) = cls2.GetValue(col_det.TRI_3)
            pData(col_det.TRI_4) = cls2.GetValue(col_det.TRI_4)
            pData(col_det.TOTAL_AMT) = cls2.GetValue(col_det.TOTAL_AMT)
            
            tmpArray.Add pData
            ReDim pData(0 To col_det.count) As String
       Next j
       If j = 0 Then tmpArray.Add pData
      Call CloneMarray(tmpArray, tmpArray2)
      mCollection.Add tmpArray2
   
   Next i

   GetData = True
   NotHaveData = False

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
Dim j As Long
Dim strPrint As String
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim count As Long
Dim tmpTotal As String
Dim tmpBG As String

Dim tmp01 As Double
Dim tmp02 As Double
Dim tmp03 As Double
Dim tmp04 As Double
Dim tmp05 As Double
Dim tmp06 As Double
Dim tmp07 As Double
Dim tmp08 As Double
Dim tmp09 As Double

Dim tmp001 As Double
Dim tmp002 As Double
Dim tmp003 As Double
Dim tmp004 As Double
Dim tmp005 As Double
Dim tmp006 As Double
Dim tmp007 As Double
Dim tmp008 As Double
Dim tmp009 As Double

Dim strSumPO As String
Dim strSumI As String
Dim strSumH As String
Dim strSumE As String

Dim txtSumHei As Double

Dim tmpType As String
Dim tmpNum As Double
Dim Osum As Double
Dim Tsum As Double
Dim curRow As Long
Dim IsFontBold As Boolean
Dim digit As Integer

      C_HEAD_FILE_FORMAT = "^200|" & VSP_NEW_LINE
      COLUMN_FORMAT = "!0|^44|^19|^19|^19|^21|^19|^19|^19|!^21" & VSP_NEW_LINE
      COLUMN_FORMAT2 = "!0|^44|^78|^!78" & VSP_NEW_LINE
      DETAIL_FORMAT = "!0|<44|>19|>19|>19|>21|>19|>19|>19|>!21" & VSP_NEW_LINE

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      iHeader = 1
      
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         count = 1

      txtSumHei = .currentY
      
      If NotHaveData Then
         blnNextPeriod = True
         .NewPage
      End If
      
        For i = 1 To mCArray.ItemCount
             
             blnNextPeriod = False
             
            .TableBorder = tbAll
            .FontBold = G_FONTBOLDDETAIL
            Call CloneMarray(mCollection(i), mCArray_Detail)
            tmpNum = 0
            digit = 0
            
            For j = 1 To mCArray_Detail.ItemCount
                If mCArray_Detail(j, col_det.ORDER_NO) <> "1" And _
                   mCArray_Detail(j, col_det.GROUP_TYPE) <> "A" Then Exit For
                tmp01 = tmp01 + val(mCArray_Detail(j, col_det.MONTH01_AMT))
                tmp02 = tmp02 + val(mCArray_Detail(j, col_det.MONTH02_AMT))
                tmp03 = tmp03 + val(mCArray_Detail(j, col_det.MONTH03_AMT))
                tmp04 = tmp04 + val(mCArray_Detail(j, col_det.TRI_1))
                tmp05 = tmp05 + val(mCArray_Detail(j, col_det.MONTH04_AMT))
                tmp06 = tmp06 + val(mCArray_Detail(j, col_det.MONTH05_AMT))
                tmp07 = tmp07 + val(mCArray_Detail(j, col_det.MONTH06_AMT))
                tmp08 = tmp08 + val(mCArray_Detail(j, col_det.TRI_2))
            Next j
            
            For j = 1 To mCArray_Detail.ItemCount
               
                curRow = 1
                If mCArray_Detail(j, col_det.GROUP_TYPE) <> mCArray_Detail(j - 1, col_det.GROUP_TYPE) Or _
                   mCArray_Detail(j, col_det.BUDGET_TYPE) <> mCArray_Detail(j - 1, col_det.BUDGET_TYPE) Then
                   
                        If mCArray_Detail(j, col_det.BUDGET_TYPE) = "-" And _
                           mCArray_Detail(j, col_det.GROUP_TYPE) = "A" Then
                              tmpType = "ค่าใช้จ่ายค้างจ่ายปีก่อน"
                        End If
                        If mCArray_Detail(j, col_det.BUDGET_TYPE) = "-" And _
                           mCArray_Detail(j, col_det.GROUP_TYPE) = "B" Then
                              tmpType = ""
                        End If
                        If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
                              tmpType = "1. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                              tmpNum = 1
                        End If
                        If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                              tmpType = "2. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                              tmpNum = 2
                        End If
                        If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
                              tmpType = "3. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                              tmpNum = 3
                        End If
                        If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
                              tmpType = "4. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                              tmpNum = 4
                        End If
                        If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
                              tmpType = "5. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                              tmpNum = 5
                        End If
                        
                        If mCArray_Detail(j, col_det.GROUP_TYPE) = "A" Then
                            strPrint = "|" & tmpType & "|" & _
                                        Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                                        Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                                        Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                                        Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08))
                            tmp01 = 0
                            tmp02 = 0
                            tmp03 = 0
                            tmp04 = 0
                            tmp05 = 0
                            tmp06 = 0
                            tmp07 = 0
                            tmp08 = 0
                        Else
                            strPrint = "|" & tmpType & "||||||||"
                        End If
                        
                        If mCArray_Detail(j, col_det.GROUP_TYPE) <> "B" Then
                            Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                            If txtSumHei > .PageHeightBeforeNewPage Then
                                .NewPage
                                txtSumHei = .currentY
                            End If
                            
                            .StartTable
                                  Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                                  Call .TableCell(True, tcFontBold, 1, 2)
                                  curRow = curRow + 1
                            .EndTable
                        End If
                        
                End If
                If mCArray_Detail(j, col_det.STYLE_ID) = 1 And mCArray_Detail(j, col_det.GROUP_TYPE) <> "A" Then
                     IsFontBold = True
                Else
                     IsFontBold = False
                End If
                strPrint = "|"
                If tmpNum > 0 Then
                     tmpNum = tmpNum + 0.1
                     strPrint = strPrint & "   " & tmpNum & " "
                     IsFontBold = False
                Else
                     If mCArray_Detail(j, col_det.GROUP_TYPE) = "A" Then strPrint = strPrint & "   "
                End If
                                           
               If mCArray_Detail(j, col_det.GROUP_TYPE) <> "B" Then
                    digit = 2
               Else
                    digit = 0
               End If
                                           
               strPrint = strPrint & mCArray_Detail(j, col_det.ACC_GROUP_NAME) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.MONTH01_AMT), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.MONTH02_AMT), digit) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.MONTH03_AMT), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.TRI_1), digit) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.MONTH04_AMT), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.MONTH05_AMT), digit) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.MONTH06_AMT), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.TRI_2), digit)

                Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                If txtSumHei > .PageHeightBeforeNewPage Then
                      .NewPage
                      txtSumHei = .currentY
                End If
                .StartTable
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.9||||||||")
                If IsFontBold Then
                      Call .TableCell(True, tcFontBold, 1, 2)
                End If
                curRow = curRow + 1
                IsFontBold = True
                .EndTable
                            
                If mCArray_Detail(j, col_det.GROUP_TYPE) = "A" And _
                   mCArray_Detail(j + 1, col_det.GROUP_TYPE) <> "A" Then
                
                    strPrint = "|แผนปีปัจจุบัน||||||||"
                    Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                    If txtSumHei > .PageHeightBeforeNewPage Then
                           .NewPage
                           txtSumHei = .currentY
                    End If
                    .StartTable
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    Call .TableCell(True, tcFontBold, 1, 2)
                    curRow = curRow + 1
                    .EndTable
                    
                    strPrint = "|ผลผลิตที่ 1 การให้เช่าเครื่องจักรกล||||||||"
                    Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                    If txtSumHei > .PageHeightBeforeNewPage Then
                           .NewPage
                           txtSumHei = .currentY
                    End If
                    .StartTable
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    Call .TableCell(True, tcFontBold, 1, 2)
                    curRow = curRow + 1
                    .EndTable
                End If
                                 
            If mCArray_Detail(j, col_det.GROUP_TYPE) <> "A" And mCArray_Detail(j, col_det.GROUP_TYPE) <> "B" Then
                tmp01 = tmp01 + val(mCArray_Detail(j, col_det.MONTH01_AMT))
                tmp02 = tmp02 + val(mCArray_Detail(j, col_det.MONTH02_AMT))
                tmp03 = tmp03 + val(mCArray_Detail(j, col_det.MONTH03_AMT))
                tmp04 = tmp04 + val(mCArray_Detail(j, col_det.TRI_1))
                tmp05 = tmp05 + val(mCArray_Detail(j, col_det.MONTH04_AMT))
                tmp06 = tmp06 + val(mCArray_Detail(j, col_det.MONTH05_AMT))
                tmp07 = tmp07 + val(mCArray_Detail(j, col_det.MONTH06_AMT))
                tmp08 = tmp08 + val(mCArray_Detail(j, col_det.TRI_2))
            End If
                                                                  
           If mCArray_Detail(j, col_det.BUDGET_TYPE) <> mCArray_Detail(j + 1, col_det.BUDGET_TYPE) Or j = mCArray_Detail.ItemCount Then
                                    
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = "-" Then tmpType = ""
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then tmpType = "รวมงบบุคลากร (1)"
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then tmpType = "รวมงบดำเนินงาน (2)"
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then tmpType = "รวมงบลงทุน (4)"
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then tmpType = "รวมงบลงทุนอื่น (5)"
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then tmpType = "รวมงบรายจ่ายอื่น (6)"
                strPrint = "|" & tmpType & "|" & _
                            Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                            Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                            Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                            Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08))
                                                

                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
                        strSumI = "|รวมลงทุนผลผลิตทั้งสิ้น (4)|" & _
                                    Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                                    Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                                    Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                                    Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08))
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
                        strSumH = "|รวมลงทุนอื่นผลผลิตทั้งสิ้น (5)|" & _
                                    Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                                    Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                                    Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                                    Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08))
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
                        strSumE = "|รวมงบรายจ่ายอื่นผลผลิตทั้งสิ้น (6)|" & _
                                    Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                                    Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                                    Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                                    Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08))
                End If
                                                                        
                If tmpType <> "" Then
                        Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                        If txtSumHei > .PageHeightBeforeNewPage Then
                           .NewPage
                           txtSumHei = .currentY
                        End If
                         .StartTable
                         Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                         Call .TableCell(True, tcFontBold, 1, 2)
                         curRow = curRow + 1
                         .EndTable
                                        
                         tmp001 = tmp001 + tmp01
                         tmp002 = tmp002 + tmp02
                         tmp003 = tmp003 + tmp03
                         tmp004 = tmp004 + tmp04
                         tmp005 = tmp005 + tmp05
                         tmp006 = tmp006 + tmp06
                         tmp007 = tmp007 + tmp07
                         tmp008 = tmp008 + tmp08
                         tmp01 = 0
                         tmp02 = 0
                         tmp03 = 0
                         tmp04 = 0
                         tmp05 = 0
                         tmp06 = 0
                         tmp07 = 0
                         tmp08 = 0
               End If
                                    
                  If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                        
                        strPrint = "|รวมงบประจำ (3)=(1)+(2)|" & _
                                     Format_Money(str(tmp001)) & "|" & Format_Money(str(tmp002)) & "|" & _
                                     Format_Money(str(tmp003)) & "|" & Format_Money(str(tmp004)) & "|" & _
                                     Format_Money(str(tmp005)) & "|" & Format_Money(str(tmp006)) & "|" & _
                                     Format_Money(str(tmp007)) & "|" & Format_Money(str(tmp008))
                        
                        Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                        If txtSumHei > .PageHeightBeforeNewPage Then
                           .NewPage
                           txtSumHei = .currentY
                        End If
                        .StartTable
                        Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                        Call .TableCell(True, tcFontBold, 1, 2)
                        curRow = curRow + 1
                        .EndTable
                        
                        strSumPO = "|รวมงบประจำผลผลิตทั้งสิ้น (3)|" & _
                                     Format_Money(str(tmp001)) & "|" & Format_Money(str(tmp002)) & "|" & _
                                     Format_Money(str(tmp003)) & "|" & Format_Money(str(tmp004)) & "|" & _
                                     Format_Money(str(tmp005)) & "|" & Format_Money(str(tmp006)) & "|" & _
                                     Format_Money(str(tmp007)) & "|" & Format_Money(str(tmp008))
                  End If
            End If
        Next j
            
            
            If strSumPO <> "" Then
                  Call CalTextHeight(COLUMN_FORMAT2, strSumPO, txtSumHei)
                  If txtSumHei > .PageHeightBeforeNewPage Then
                        .NewPage
                        txtSumHei = .currentY
                  End If
                  .StartTable
                  Call .AddTable_MAdj(DETAIL_FORMAT, strSumPO, pCol(), "")
                  Call .TableCell(True, tcFontBold, 1, 2)
                  curRow = curRow + 1
                  .EndTable
            End If

            If strSumI <> "" Then
                  Call CalTextHeight(COLUMN_FORMAT2, strSumI, txtSumHei)
                  If txtSumHei > .PageHeightBeforeNewPage Then
                        .NewPage
                        txtSumHei = .currentY
                  End If
                  .StartTable
                  Call .AddTable_MAdj(DETAIL_FORMAT, strSumI, pCol(), "")
                  Call .TableCell(True, tcFontBold, 1, 2)
                  curRow = curRow + 1
                  .EndTable
            End If

            If strSumH <> "" Then
                  Call CalTextHeight(COLUMN_FORMAT2, strSumH, txtSumHei)
                  If txtSumHei > .PageHeightBeforeNewPage Then
                        .NewPage
                        txtSumHei = .currentY
                  End If
                  .StartTable
                  Call .AddTable_MAdj(DETAIL_FORMAT, strSumH, pCol(), "")
                  Call .TableCell(True, tcFontBold, 1, 2)
                  curRow = curRow + 1
                  .EndTable
            End If

            If strSumE <> "" Then
                  Call CalTextHeight(COLUMN_FORMAT2, strSumE, txtSumHei)
                  If txtSumHei > .PageHeightBeforeNewPage Then
                        .NewPage
                        txtSumHei = .currentY
                  End If
                  .StartTable
                  Call .AddTable_MAdj(DETAIL_FORMAT, strSumE, pCol(), "")
                  Call .TableCell(True, tcFontBold, 1, 2)
                  curRow = curRow + 1
                  .EndTable
            End If
            
            strPrint = "|รวมงบโครงการทั้งสิ้น = (3)+(4)+(5)+(6)|" & _
                        Format_Money(str(tmp001)) & "|" & Format_Money(str(tmp002)) & "|" & _
                        Format_Money(str(tmp003)) & "|" & Format_Money(str(tmp004)) & "|" & _
                        Format_Money(str(tmp005)) & "|" & Format_Money(str(tmp006)) & "|" & _
                        Format_Money(str(tmp007)) & "|" & Format_Money(str(tmp008))
            Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
            If txtSumHei > .PageHeightBeforeNewPage Then
                   .NewPage
                   txtSumHei = .currentY
            End If
            .StartTable
            Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
            Call .TableCell(True, tcFontBold, 1, 2)
            .EndTable
            
            tmp01 = 0
            tmp02 = 0
            tmp03 = 0
            tmp04 = 0
            tmp05 = 0
            tmp06 = 0
            tmp07 = 0
            tmp08 = 0
            tmp001 = 0
            tmp002 = 0
            tmp003 = 0
            tmp004 = 0
            tmp005 = 0
            tmp006 = 0
            tmp007 = 0
            tmp008 = 0
                                              
         blnNextPeriod = True
         .NewPage
         txtSumHei = .currentY
            
         COLUMN_FORMAT = "!0|^44|^16|^16|^16|^19|^16|^16|^16|^19|^!22" & VSP_NEW_LINE
         COLUMN_FORMAT2 = "!0|^44|^67|^67|^!22" & VSP_NEW_LINE
         DETAIL_FORMAT = "!0|<44|>16|>16|>16|>19|>16|>16|>16|>19|>!22" & VSP_NEW_LINE
            
      
        .TableBorder = tbAll
        .FontBold = False
        Call CloneMarray(mCollection(i), mCArray_Detail)
        tmpNum = 0
        digit = 0
        
        For j = 1 To mCArray_Detail.ItemCount
                If mCArray_Detail(j, col_det.ORDER_NO) <> "1" And _
                   mCArray_Detail(j, col_det.GROUP_TYPE) <> "A" Then Exit For
                tmp01 = tmp01 + val(mCArray_Detail(j, col_det.MONTH07_AMT))
                tmp02 = tmp02 + val(mCArray_Detail(j, col_det.MONTH08_AMT))
                tmp03 = tmp03 + val(mCArray_Detail(j, col_det.MONTH09_AMT))
                tmp04 = tmp04 + val(mCArray_Detail(j, col_det.TRI_3))
                tmp05 = tmp05 + val(mCArray_Detail(j, col_det.MONTH10_AMT))
                tmp06 = tmp06 + val(mCArray_Detail(j, col_det.MONTH11_AMT))
                tmp07 = tmp07 + val(mCArray_Detail(j, col_det.MONTH12_AMT))
                tmp08 = tmp08 + val(mCArray_Detail(j, col_det.TRI_4))
                tmp09 = tmp09 + val(mCArray_Detail(j, col_det.TOTAL_AMT))
        Next j
        
        For j = 1 To mCArray_Detail.ItemCount
            
            curRow = 1
            If mCArray_Detail(j, col_det.GROUP_TYPE) <> mCArray_Detail(j - 1, col_det.GROUP_TYPE) Or _
                   mCArray_Detail(j, col_det.BUDGET_TYPE) <> mCArray_Detail(j - 1, col_det.BUDGET_TYPE) Then
                   
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = "-" And _
                   mCArray_Detail(j, col_det.GROUP_TYPE) = "A" Then
                        tmpType = mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = "-" And _
                   mCArray_Detail(j, col_det.GROUP_TYPE) = "B" Then
                        tmpType = ""
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
                        tmpType = "1. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                        tmpNum = 1
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                        tmpType = "2. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                        tmpNum = 2
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
                        tmpType = "3. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                        tmpNum = 3
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
                        tmpType = "4. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                        tmpNum = 4
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
                        tmpType = "5. " & mCArray_Detail(j, col_det.BUDGET_TYPE_NAME)
                        tmpNum = 5
                End If
                
                If mCArray_Detail(j, col_det.GROUP_TYPE) = "A" Then
                    strPrint = "|" & tmpType & "|" & _
                            Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                            Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                            Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                            Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08)) & "|" & Format_Money(str(tmp09))
                    tmp01 = 0
                    tmp02 = 0
                    tmp03 = 0
                    tmp04 = 0
                    tmp05 = 0
                    tmp06 = 0
                    tmp07 = 0
                    tmp08 = 0
                    tmp09 = 0
                Else
                    strPrint = "|" & tmpType & "|||||||||"
                End If
                  
                If mCArray_Detail(j, col_det.GROUP_TYPE) <> "B" Then
                    Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                    If txtSumHei > .PageHeightBeforeNewPage Then
                        .NewPage
                        txtSumHei = .currentY
                    End If
                    .StartTable
                        Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                        Call .TableCell(True, tcFontBold, 1, 2)
                        curRow = curRow + 1
                    .EndTable
                End If
            End If

            If mCArray_Detail(j, col_det.STYLE_ID) = "1" Then
                IsFontBold = True
            Else
                IsFontBold = False
            End If
            
            strPrint = "|"
            If tmpNum > 0 Then
                tmpNum = tmpNum + 0.1
                strPrint = strPrint & "   " & tmpNum & " "
                IsFontBold = False
            Else
                If mCArray_Detail(j, col_det.GROUP_TYPE) = "A" Then strPrint = strPrint & "   "
            End If
            
            If mCArray_Detail(j, col_det.GROUP_TYPE) <> "B" Then
                digit = 2
            Else
                digit = 0
            End If
            
            strPrint = strPrint & mCArray_Detail(j, col_det.ACC_GROUP_NAME) & "|" & _
                              Format_Money(mCArray_Detail(j, col_det.MONTH07_AMT), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.MONTH08_AMT), digit) & "|" & _
                              Format_Money(mCArray_Detail(j, col_det.MONTH09_AMT), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.TRI_3), digit) & "|" & _
                              Format_Money(mCArray_Detail(j, col_det.MONTH10_AMT), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.MONTH11_AMT), digit) & "|" & _
                              Format_Money(mCArray_Detail(j, col_det.MONTH12_AMT), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.TRI_4), digit) & "|" & _
                              Format_Money(mCArray_Detail(j, col_det.TOTAL_AMT), digit)
                              
           Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
           If txtSumHei > .PageHeightBeforeNewPage Then
                  .NewPage
                  txtSumHei = .currentY
            End If
            .StartTable
            Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.9|||||||||")
            If IsFontBold = True Then
                Call .TableCell(True, tcFontBold, 1, 2)
            End If
            curRow = curRow + 1
            .EndTable
                                 
            If mCArray_Detail(j, col_det.GROUP_TYPE) = "A" And _
               mCArray_Detail(j + 1, col_det.GROUP_TYPE) <> "A" Then
            
                strPrint = "|แผนปีปัจจุบัน|||||||||"
                Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                If txtSumHei > .PageHeightBeforeNewPage Then
                     .NewPage
                     txtSumHei = .currentY
                End If
                .StartTable
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                Call .TableCell(True, tcFontBold, 1, 2)
                curRow = curRow + 1
                .EndTable
                
                strPrint = "|ผลผลิตที่ 1 การให้เช่าเครื่องจักรกล|||||||||"
                Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                If txtSumHei > .PageHeightBeforeNewPage Then
                      .NewPage
                      txtSumHei = .currentY
                End If
                .StartTable
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                Call .TableCell(True, tcFontBold, 1, 2)
                curRow = curRow + 1
                .EndTable
                
            End If
                                 
            If mCArray_Detail(j, col_det.GROUP_TYPE) <> "A" And mCArray_Detail(j, col_det.GROUP_TYPE) <> "B" Then
                tmp01 = tmp01 + val(mCArray_Detail(j, col_det.MONTH07_AMT))
                tmp02 = tmp02 + val(mCArray_Detail(j, col_det.MONTH08_AMT))
                tmp03 = tmp03 + val(mCArray_Detail(j, col_det.MONTH09_AMT))
                tmp04 = tmp04 + val(mCArray_Detail(j, col_det.TRI_3))
                tmp05 = tmp05 + val(mCArray_Detail(j, col_det.MONTH10_AMT))
                tmp06 = tmp06 + val(mCArray_Detail(j, col_det.MONTH11_AMT))
                tmp07 = tmp07 + val(mCArray_Detail(j, col_det.MONTH12_AMT))
                tmp08 = tmp08 + val(mCArray_Detail(j, col_det.TRI_4))
                tmp09 = tmp09 + val(mCArray_Detail(j, col_det.TOTAL_AMT))
            End If
                                 
            If mCArray_Detail(j, col_det.BUDGET_TYPE) <> mCArray_Detail(j + 1, col_det.BUDGET_TYPE) Or j = mCArray_Detail.ItemCount Then
              
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = "-" Then tmpType = ""
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then tmpType = "รวมงบบุคลากร (1)"
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then tmpType = "รวมงบดำเนินงาน (2)"
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then tmpType = "รวมงบลงทุน (4)"
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then tmpType = "รวมงบลงทุนอื่น (5)"
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then tmpType = "รวมงบรายจ่ายอื่น (6)"
                strPrint = "|" & tmpType & "|" & _
                            Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                            Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                            Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                            Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08)) & "|" & Format_Money(str(tmp09))
                            
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
                   strSumI = "|รวมลงทุนผลผลิตทั้งสิ้น (4)|" & _
                              Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                              Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                              Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                              Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08)) & "|" & Format_Money(str(tmp09))
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
                   strSumH = "|รวมลงทุนอื่นผลผลิตทั้งสิ้น (5)|" & _
                              Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                              Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                              Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                              Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08)) & "|" & Format_Money(str(tmp09))
                End If
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
                   strSumE = "|รวมงบรายจ่ายอื่นผลผลิตทั้งสิ้น (6)|" & _
                              Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                              Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                              Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|" & _
                              Format_Money(str(tmp07)) & "|" & Format_Money(str(tmp08)) & "|" & Format_Money(str(tmp09))
                End If
                            
                If tmpType <> "" Then
                     .StartTable
                     Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                     If txtSumHei > .PageHeightBeforeNewPage Then
                           .NewPage
                           txtSumHei = .currentY
                     End If
                     .StartTable
                      Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                      Call .TableCell(True, tcFontBold, 1, 2)
                      curRow = curRow + 1
                     .EndTable
                      tmp001 = tmp001 + tmp01
                      tmp002 = tmp002 + tmp02
                      tmp003 = tmp003 + tmp03
                      tmp004 = tmp004 + tmp04
                      tmp005 = tmp005 + tmp05
                      tmp006 = tmp006 + tmp06
                      tmp007 = tmp007 + tmp07
                      tmp008 = tmp008 + tmp08
                      tmp009 = tmp009 + tmp09
                      tmp01 = 0
                      tmp02 = 0
                      tmp03 = 0
                      tmp04 = 0
                      tmp05 = 0
                      tmp06 = 0
                      tmp07 = 0
                      tmp08 = 0
                      tmp09 = 0
                End If
                
                If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                   strPrint = "|รวมงบประจำ (3)=(1)+(2)|" & _
                        Format_Money(str(tmp001)) & "|" & Format_Money(str(tmp002)) & "|" & _
                        Format_Money(str(tmp003)) & "|" & Format_Money(str(tmp004)) & "|" & _
                        Format_Money(str(tmp005)) & "|" & Format_Money(str(tmp006)) & "|" & _
                        Format_Money(str(tmp007)) & "|" & Format_Money(str(tmp008)) & "|" & Format_Money(str(tmp009))
                        
                   Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                   If txtSumHei > .PageHeightBeforeNewPage Then
                      .NewPage
                      txtSumHei = .currentY
                   End If
                   .StartTable
                   Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                   Call .TableCell(True, tcFontBold, 1, 2)
                   curRow = curRow + 1
                   .EndTable
                   
                   strSumPO = "|รวมงบประจำผลผลิตทั้งสิ้น (3)|" & _
                               Format_Money(str(tmp001)) & "|" & Format_Money(str(tmp002)) & "|" & _
                               Format_Money(str(tmp003)) & "|" & Format_Money(str(tmp004)) & "|" & _
                               Format_Money(str(tmp005)) & "|" & Format_Money(str(tmp006)) & "|" & _
                               Format_Money(str(tmp007)) & "|" & Format_Money(str(tmp008)) & "|" & Format_Money(str(tmp009))
                End If
            End If
        Next j
                    
         If strSumPO <> "" Then
            Call CalTextHeight(COLUMN_FORMAT2, strSumPO, txtSumHei)
            If txtSumHei > .PageHeightBeforeNewPage Then
                  .NewPage
                  txtSumHei = .currentY
            End If
            .StartTable
            Call .AddTable_MAdj(DETAIL_FORMAT, strSumPO, pCol(), "")
            Call .TableCell(True, tcFontBold, 1, 2)
            curRow = curRow + 1
            .EndTable
         End If

         If strSumI <> "" Then
            Call CalTextHeight(COLUMN_FORMAT2, strSumI, txtSumHei)
            If txtSumHei > .PageHeightBeforeNewPage Then
                  .NewPage
                  txtSumHei = .currentY
            End If
            .StartTable
            Call .AddTable_MAdj(DETAIL_FORMAT, strSumI, pCol(), "")
            Call .TableCell(True, tcFontBold, 1, 2)
            curRow = curRow + 1
            .EndTable
         End If

         If strSumH <> "" Then
            Call CalTextHeight(COLUMN_FORMAT2, strSumH, txtSumHei)
            If txtSumHei > .PageHeightBeforeNewPage Then
                  .NewPage
                  txtSumHei = .currentY
            End If
            .StartTable
            Call .AddTable_MAdj(DETAIL_FORMAT, strSumH, pCol(), "")
            Call .TableCell(True, tcFontBold, 1, 2)
            curRow = curRow + 1
            .EndTable
         End If

         If strSumE <> "" Then
            Call CalTextHeight(COLUMN_FORMAT2, strSumE, txtSumHei)
            If txtSumHei > .PageHeightBeforeNewPage Then
                  .NewPage
                  txtSumHei = .currentY
            End If
            .StartTable
            Call .AddTable_MAdj(DETAIL_FORMAT, strSumE, pCol(), "")
            Call .TableCell(True, tcFontBold, 1, 2)
            curRow = curRow + 1
            .EndTable
         End If
         
        strPrint = "|รวมงบโครงการทั้งสิ้น = (3)+(4)+(5)+(6)|" & _
                   Format_Money(str(tmp001)) & "|" & Format_Money(str(tmp002)) & "|" & _
                   Format_Money(str(tmp003)) & "|" & Format_Money(str(tmp004)) & "|" & _
                   Format_Money(str(tmp005)) & "|" & Format_Money(str(tmp006)) & "|" & _
                   Format_Money(str(tmp007)) & "|" & Format_Money(str(tmp008)) & "|" & Format_Money(str(tmp009))
        
        Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
        If txtSumHei > .PageHeightBeforeNewPage Then
                  .NewPage
                  txtSumHei = .currentY
        End If
        .StartTable
        Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
        Call .TableCell(True, tcFontBold, 1, 2)
        .EndTable
      
      iHeader = iHeader + 1

    Next i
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
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
   Dim strDate As String
   Dim strFormat As String
   
   With mvsp
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


'      Call .AddTable("^100|" & VSP_NEW_LINE, "", "รายงานแผนการใช้จ่ายเงินนอกงบประมาณประเภททุนหมุนเวียนที่ขอประมาณการรายจ่ายกับกระทรวงการคลัง |" & VSP_NEW_LINE, pCol())
'
'      .StartTable
'         Call .AddTable("^30|^40|>30|" & VSP_NEW_LINE, "", "|ประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & "|" & VSP_NEW_LINE, pCol())
'
'         Call .TableCell(False, tcFontBold, 1, 3)
'         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
'      Call .AddTable("^100|" & VSP_NEW_LINE, "", "ชื่อทุน เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|" & VSP_NEW_LINE, pCol())

      sHeader1 = "รายงานแผนการใช้จ่ายเงินนอกงบประมาณประเภททุนหมุนเวียนที่ขอประมาณการรายจ่ายกับกระทรวงการคลัง"
      sHeader2 = "ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      sHeader3 = "ชื่อทุน เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"

      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<0|^100|>0;", fmtHeader3:="<20|^60|>20;")
      
      'Call .AddTable("^100|" & VSP_NEW_LINE, "", "ชื่อทุน เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|" & VSP_NEW_LINE, pCol())
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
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

   Dim tbdTemp As TableBorderSettings
   Dim fbTemp As Boolean
   Dim strPrint  As String
   Dim sTableHead As String
   
   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      fbTemp = .FontBold
      
      i = iHeader
      
      If Not blnNextPeriod Then
         'Header --------------------------------------------------------------------------------
         .CancelPrintFile = True
         .FontBold = True
         .TableBorder = tbNone
         strPrint = "ส่วนราชการ / รัฐวิสาหกิจเจ้าสังกัด " & mParam(FC_REPORT_OWNER_NAME) & "|ชื่อผู้รายงาน " & mParam(FC_REPORTER_NAME) & "|ตำแหน่ง " & mParam(FC_REPORTER_POS)
         Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
         strPrint = "วัน / เดือน / ปี ที่รายงาน " & ThaiLongDate(mParam(FC_REPORT_DATE)) & "|หน่วยงาน " & mParam(FC_REPORTER_ORG) & "|ส่วน / กอง / สำนัก " & mParam(FC_REPORTER_DIV)
         Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
         strPrint = "|โทรศัพท์ " & mParam(FC_REPORTER_TEL) & "|โทรสาร " & mParam(FC_REPORTER_FAX)
         Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
         strPrint = "|||||||||หน่วย:บาท|"
         Call .AddTable_MAdj("0|<36|>20|>20|>20|>22|>20|>20|>20|^22" & VSP_NEW_LINE, strPrint, pCol(), "")
   
   
      '           ' Table --------------------------------------------------------------------------------
         .CancelPrintFile = False
         .FontBold = True
         .TableBorder = tbColumns
         Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 1, 4)
         strPrint = "|รายการ|ไตรมาส 1|ไตรมาส 2"
         Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pCol(), "")
         Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 3, 4)
         strPrint = "||ต.ค. " & mParam("BUDGET_YEAR") - 2501 & "|พ.ย. " & mParam("BUDGET_YEAR") - 2501 & _
                           "|ธ.ค. " & mParam("BUDGET_YEAR") - 2501 & "|รวมไตรมาส" & _
                           "|ม.ค. " & mParam("BUDGET_YEAR") - 2500 & "|ก.พ. " & mParam("BUDGET_YEAR") - 2500 & _
                           "|มี.ค. " & mParam("BUDGET_YEAR") - 2500 & "|รวมไตรมาส"
         Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
         Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 1, 4)
      Else
         COLUMN_FORMAT = "!0|^44|^16|^16|^16|^19|^16|^16|^16|^19|^!22" & VSP_NEW_LINE
         COLUMN_FORMAT2 = "!0|^44|^67|^67|^!22" & VSP_NEW_LINE
         DETAIL_FORMAT = "!0|<44|>16|>16|>16|>19|>16|>16|>16|>19|>!22" & VSP_NEW_LINE
         
         'Header 2--------------------------------------------------------------------------------
         .CancelPrintFile = True
         .FontBold = True
         .TableBorder = tbNone
         strPrint = "ส่วนราชการ / รัฐวิสาหกิจเจ้าสังกัด " & mParam(FC_REPORT_OWNER_NAME) & "|ชื่อผู้รายงาน " & mParam(FC_REPORTER_NAME) & "|ตำแหน่ง " & mParam(FC_REPORTER_POS)
         Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
         strPrint = "วัน / เดือน / ปี ที่รายงาน " & ThaiLongDate(mParam(FC_REPORT_DATE)) & "|หน่วยงาน " & mParam(FC_REPORTER_ORG) & "|ส่วน / กอง / สำนัก " & mParam(FC_REPORTER_DIV)
         Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
         strPrint = "|โทรศัพท์ " & mParam(FC_REPORTER_TEL) & "|โทรสาร " & mParam(FC_REPORTER_FAX)
         Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
         strPrint = "||||||||||หน่วย:บาท|"
         Call .AddTable_MAdj("0|<36|>17|>17|>17|>20|>17|>17|>17|>20|^22" & VSP_NEW_LINE, strPrint, pCol(), "")
             
             
          'Table2 --------------------------------------------------------------------------------
          .CancelPrintFile = False
          .FontBold = True
          .TableBorder = tbColumns
          Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 1, 5)
          strPrint = "|รายการ|ไตรมาส 3|ไตรมาส 4|รวมทั้งสิ้น"
          Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pCol(), "")
          Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 3, 4)
          strPrint = "||เม.ย. " & mParam("BUDGET_YEAR") - 2500 & "|พ.ค. " & mParam("BUDGET_YEAR") - 2500 & _
                            "|มิ.ย. " & mParam("BUDGET_YEAR") - 2500 & "|รวมไตรมาส" & _
                            "|ก.ค. " & mParam("BUDGET_YEAR") - 2500 & "|ส.ค. " & mParam("BUDGET_YEAR") - 2500 & _
                            "|ก.ย. " & mParam("BUDGET_YEAR") - 2500 & "|รวมไตรมาส|"
          Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
          Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 1, 5)
      End If
       
      .TableBorder = tbdTemp
      .FontBold = fbTemp
       
   End With
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub CalTextHeight(ByVal textFormat As String, ByVal textCal As String, ByRef textHeight As Double)
    mvsp.CalcTable = VSP_CalTable(textFormat, mvsp.PageWidth - mvsp.MarginLeft - mvsp.MarginRight, pCol(), VSP_NEW_LINE) & textCal
    textHeight = textHeight + mvsp.TextHei
End Sub





