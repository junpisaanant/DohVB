VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR109"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR109"
Private Const SCREEN_ID = "ACCR109"
Private Const TITLE_NAME = "รายงานผลการใช้จ่ายเงินนอกงบประมาณรายเดือน"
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
Private pCol() As Long
Private sLAST_DATE As String
Private mCollection As Collection
Private mCollection2 As Collection
Dim stmp As String
Dim tmpArray As CgrdArray
Dim tmpArray2 As CgrdArray

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer
Private isLastPage As Boolean

Private Enum COL
REPORTER_NAME
REPORTER_POS
REPORTER_ORG
REPORTER_DIV
REPORTER_TEL
REPORTER_FAX
count
End Enum

Private Enum col_det
RECORD_COUNT
ORDER_NO
GROUP_TYPE
BUDGET_TYPE
BUDGET_TYPE_NAME
ACC_GROUP_NAME
BF_AMT_PLAN
BF_AMT_RESULT
CUR_AMT_PLAN
CUR_AMT_RESULT
CF_AMT_PLAN
CF_AMT_RESULT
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

   
   Set mCArray_Detail = New CgrdArray
   Set mCArray_Tranf = New CgrdArray
   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Call mCArray_Detail.init(col_det.count)
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Set mCollection = New Collection
   Set mCollection2 = New Collection
   Set tmpArray2 = New CgrdArray
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_MONTH", mParam("BUDGET_MONTH")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR109", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

 '   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "HEADER_ROW_COUNT"))
   rowCount2 = val(SASDGetValue(gSaSc, rcode, "DETAIL_ROW_COUNT"))
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls2.init(gSaSc, columnpipe, Rowcount, col_det.count, rcode)
   Call cls.SetValue(COL.REPORTER_NAME, "REPORTER_NAME")
   Call cls.SetValue(COL.REPORTER_POS, "REPORTER_POS")
   Call cls.SetValue(COL.REPORTER_ORG, "REPORTER_ORG")
   Call cls.SetValue(COL.REPORTER_DIV, "REPORTER_DIV")
   Call cls.SetValue(COL.REPORTER_TEL, "REPORTER_TEL")
   Call cls.SetValue(COL.REPORTER_FAX, "REPORTER_FAX")

   Call cls2.SetValue(col_det.ORDER_NO, "ORDER_NO")
   Call cls2.SetValue(col_det.GROUP_TYPE, "GROUP_TYPE")
   Call cls2.SetValue(col_det.BUDGET_TYPE, "BUDGET_TYPE")
   Call cls2.SetValue(col_det.BUDGET_TYPE_NAME, "BUDGET_TYPE_NAME")
   Call cls2.SetValue(col_det.ACC_GROUP_NAME, "ACC_GROUP_NAME")
   Call cls2.SetValue(col_det.BF_AMT_PLAN, "BF_AMT_PLAN")
   Call cls2.SetValue(col_det.BF_AMT_RESULT, "BF_AMT_RESULT")
   Call cls2.SetValue(col_det.CUR_AMT_PLAN, "CUR_AMT_PLAN")
   Call cls2.SetValue(col_det.CUR_AMT_RESULT, "CUR_AMT_RESULT")
   Call cls2.SetValue(col_det.CF_AMT_PLAN, "CF_AMT_PLAN")
   Call cls2.SetValue(col_det.CF_AMT_RESULT, "CF_AMT_RESULT")
   Call cls2.SetValue(col_det.STYLE_ID, "STYLE_ID")
      
'    'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.REPORTER_NAME) = cls.GetValue(COL.REPORTER_NAME)
      pData(COL.REPORTER_POS) = cls.GetValue(COL.REPORTER_POS)
      pData(COL.REPORTER_ORG) = cls.GetValue(COL.REPORTER_ORG)
      pData(COL.REPORTER_DIV) = cls.GetValue(COL.REPORTER_DIV)
      pData(COL.REPORTER_TEL) = cls.GetValue(COL.REPORTER_TEL)
      pData(COL.REPORTER_FAX) = cls.GetValue(COL.REPORTER_FAX)
      mCArray.Add pData
   Next i
   
   For i = 0 To rowCount2 - 1
      ReDim pData(col_det.count) As String
      ReDim pData(0 To col_det.count) As String
      pData(col_det.ORDER_NO) = cls2.GetValue(col_det.ORDER_NO)
      pData(col_det.GROUP_TYPE) = cls2.GetValue(col_det.GROUP_TYPE)
      pData(col_det.BUDGET_TYPE) = cls2.GetValue(col_det.BUDGET_TYPE)
      pData(col_det.BUDGET_TYPE_NAME) = cls2.GetValue(col_det.BUDGET_TYPE_NAME)
      pData(col_det.ACC_GROUP_NAME) = cls2.GetValue(col_det.ACC_GROUP_NAME)
      pData(col_det.BF_AMT_PLAN) = cls2.GetValue(col_det.BF_AMT_PLAN)
      pData(col_det.BF_AMT_RESULT) = cls2.GetValue(col_det.BF_AMT_RESULT)
      pData(col_det.CUR_AMT_PLAN) = cls2.GetValue(col_det.CUR_AMT_PLAN)
      pData(col_det.CUR_AMT_RESULT) = cls2.GetValue(col_det.CUR_AMT_RESULT)
      pData(col_det.CF_AMT_PLAN) = cls2.GetValue(col_det.CF_AMT_PLAN)
      pData(col_det.CF_AMT_RESULT) = cls2.GetValue(col_det.CF_AMT_RESULT)
      pData(col_det.STYLE_ID) = cls2.GetValue(col_det.STYLE_ID)
      mCArray_Detail.Add pData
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
Dim tmpSumO1 As Double
Dim tmpSumO2 As Double
Dim tmpSumO3 As Double
Dim tmpSumO4 As Double
Dim tmpSumO5 As Double
Dim tmpSumO6 As Double
Dim tmpSumP1 As Double
Dim tmpSumP2 As Double
Dim tmpSumP3 As Double
Dim tmpSumP4 As Double
Dim tmpSumP5 As Double
Dim tmpSumP6 As Double
Dim tmpSumI1 As Double
Dim tmpSumI2 As Double
Dim tmpSumI3 As Double
Dim tmpSumI4 As Double
Dim tmpSumI5 As Double
Dim tmpSumI6 As Double
Dim tmpSumH1 As Double
Dim tmpSumH2 As Double
Dim tmpSumH3 As Double
Dim tmpSumH4 As Double
Dim tmpSumH5 As Double
Dim tmpSumH6 As Double
Dim tmpSumE1 As Double
Dim tmpSumE2 As Double
Dim tmpSumE3 As Double
Dim tmpSumE4 As Double
Dim tmpSumE5 As Double
Dim tmpSumE6 As Double

Dim tmpType As String
Dim tmpNum As Double
Dim Osum As Double
Dim Tsum As Double
Dim curRow As Long
Dim IsFontBold As Boolean
Dim txtSumHei As Double
Dim digit As Integer


      C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
      COLUMN_FORMAT = "!0|^19|^27|^27|^!27" & VSP_NEW_LINE
      COLUMN_FORMAT2 = "!0|^19|^13|^14|^13|^14|^13|^!14" & VSP_NEW_LINE
      DETAIL_FORMAT = "!0|<19|>13|>14|>13|>14|>13|>!14" & VSP_NEW_LINE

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

      For i = 1 To mCArray.ItemCount
                 
           .TableBorder = tbAll
           .FontBold = False

            tmpNum = 0
            digit = 0
            
            For j = 1 To mCArray_Detail.ItemCount
                If mCArray_Detail(j, col_det.ORDER_NO) <> "1" And _
                   mCArray_Detail(j, col_det.GROUP_TYPE) <> "A" Then Exit For
                tmp01 = tmp01 + mCArray_Detail(j, col_det.BF_AMT_PLAN)
                tmp02 = tmp02 + mCArray_Detail(j, col_det.BF_AMT_RESULT)
                tmp03 = tmp03 + mCArray_Detail(j, col_det.CUR_AMT_PLAN)
                tmp04 = tmp04 + mCArray_Detail(j, col_det.CUR_AMT_RESULT)
                tmp05 = tmp05 + mCArray_Detail(j, col_det.CF_AMT_PLAN)
                tmp06 = tmp06 + mCArray_Detail(j, col_det.CF_AMT_RESULT)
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
                                  Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|"
                        tmp01 = 0
                        tmp02 = 0
                        tmp03 = 0
                        tmp04 = 0
                        tmp05 = 0
                        tmp06 = 0
                    Else
                        strPrint = "|" & tmpType & "||||||"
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
                        .EndTable
                        
                        curRow = curRow + 1
                    End If
                    
                End If

                
                If mCArray_Detail(j, col_det.STYLE_ID) = "1" And mCArray_Detail(j, col_det.GROUP_TYPE) <> "A" Then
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
                                    Format_Money(mCArray_Detail(j, col_det.BF_AMT_PLAN), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.BF_AMT_RESULT), digit) & "|" & _
                                    Format_Money(mCArray_Detail(j, col_det.CUR_AMT_PLAN), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.CUR_AMT_RESULT), digit) & "|" & _
                                    Format_Money(mCArray_Detail(j, col_det.CF_AMT_PLAN), digit) & "|" & Format_Money(mCArray_Detail(j, col_det.CF_AMT_RESULT), digit)
                                    
                Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                If txtSumHei > .PageHeightBeforeNewPage Then
                    .NewPage
                    txtSumHei = .currentY
                End If
                .StartTable
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.9||||||")
                    If IsFontBold = True Then
                        Call .TableCell(True, tcFontBold, 1, 2)
                    End If
                    curRow = curRow + 1
                .EndTable
                        
                If mCArray_Detail(j, col_det.GROUP_TYPE) = "A" And _
                   mCArray_Detail(j + 1, col_det.GROUP_TYPE) <> "A" Then
                
                   strPrint = "|แผนปีปัจจุบัน||||||"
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
                   
                   strPrint = "|ผลผลิตที่ 1 การให้เช่าเครื่องจักรกล||||||"
                  Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                  If txtSumHei > .PageHeightBeforeNewPage Then
                        .NewPage
                        txtSumHei = .currentY
                  End If
                  .StartTable
                   Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                   Call .TableCell(True, tcFontBold, 1, 2)
                  .EndTable
                  curRow = curRow + 1
                   
                End If
                                 
                If mCArray_Detail(j, col_det.GROUP_TYPE) <> "B" Then
                    tmp01 = tmp01 + mCArray_Detail(j, col_det.BF_AMT_PLAN)
                    tmp02 = tmp02 + mCArray_Detail(j, col_det.BF_AMT_RESULT)
                    tmp03 = tmp03 + mCArray_Detail(j, col_det.CUR_AMT_PLAN)
                    tmp04 = tmp04 + mCArray_Detail(j, col_det.CUR_AMT_RESULT)
                    tmp05 = tmp05 + mCArray_Detail(j, col_det.CF_AMT_PLAN)
                    tmp06 = tmp06 + mCArray_Detail(j, col_det.CF_AMT_RESULT)
                End If
                                 
                If mCArray_Detail(j, col_det.BUDGET_TYPE) <> mCArray_Detail(j + 1, col_det.BUDGET_TYPE) Or j = mCArray_Detail.ItemCount Then
                      
                      If mCArray_Detail(j, col_det.BUDGET_TYPE) = "-" Then tmpType = ""
                      If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
                        tmpType = "รวมงบบุคลากร (1)"
                        tmpSumP1 = tmp01
                        tmpSumP2 = tmp02
                        tmpSumP3 = tmp03
                        tmpSumP4 = tmp04
                        tmpSumP5 = tmp05
                        tmpSumP6 = tmp06
                      End If
                      If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                        tmpType = "รวมงบดำเนินงาน (2)"
                        tmpSumO1 = tmp01
                        tmpSumO2 = tmp02
                        tmpSumO3 = tmp03
                        tmpSumO4 = tmp04
                        tmpSumO5 = tmp05
                        tmpSumO6 = tmp06
                      End If
                      If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
                        tmpType = "รวมงบลงทุน (4)"
                        tmpSumI1 = tmp01
                        tmpSumI2 = tmp02
                        tmpSumI3 = tmp03
                        tmpSumI4 = tmp04
                        tmpSumI5 = tmp05
                        tmpSumI6 = tmp06
                      End If
                      If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
                        tmpType = "รวมงบลงทุนอื่น (5)"
                        tmpSumH1 = tmp01
                        tmpSumH2 = tmp02
                        tmpSumH3 = tmp03
                        tmpSumH4 = tmp04
                        tmpSumH5 = tmp05
                        tmpSumH6 = tmp06
                      End If
                      If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
                        tmpType = "รวมรายจ่ายอื่น (6)"
                        tmpSumE1 = tmp01
                        tmpSumE2 = tmp02
                        tmpSumE3 = tmp03
                        tmpSumE4 = tmp04
                        tmpSumE5 = tmp05
                        tmpSumE6 = tmp06
                      End If
                      strPrint = "|" & tmpType & "|" & _
                                  Format_Money(str(tmp01)) & "|" & Format_Money(str(tmp02)) & "|" & _
                                  Format_Money(str(tmp03)) & "|" & Format_Money(str(tmp04)) & "|" & _
                                  Format_Money(str(tmp05)) & "|" & Format_Money(str(tmp06)) & "|"
                      If tmpType <> "" Then
                        Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                        If txtSumHei > .PageHeightBeforeNewPage Then
                           .NewPage
                           txtSumHei = .currentY
                        End If
                        .StartTable
                        Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                        Call .TableCell(True, tcFontBold, 1, 2)
                        .EndTable
                        curRow = curRow + 1
                      End If
                      
                      tmp01 = 0
                      tmp02 = 0
                      tmp03 = 0
                      tmp04 = 0
                      tmp05 = 0
                      tmp06 = 0
                      
                       If mCArray_Detail(j, col_det.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                            strPrint = "|รวมงบประจำ (3)=(1)+(2)|" & _
                                      Format_Money(str(tmpSumO1 + tmpSumP1)) & "|" & Format_Money(str(tmpSumO2 + tmpSumP2)) & "|" & _
                                      Format_Money(str(tmpSumO3 + tmpSumP3)) & "|" & Format_Money(str(tmpSumO4 + tmpSumP4)) & "|" & _
                                      Format_Money(str(tmpSumO5 + tmpSumP5)) & "|" & Format_Money(str(tmpSumO6 + tmpSumP6)) & "|"
                            Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
                            If txtSumHei > .PageHeightBeforeNewPage Then
                              .NewPage
                              txtSumHei = .currentY
                            End If
                            .StartTable
                            Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                            Call .TableCell(True, tcFontBold, 1, 2)
                            .EndTable
                            curRow = curRow + 1
                       End If
                      
                End If
                                 
             Next j
            
             strPrint = "|รวมงบประจำผลผลิตทั้งสิ้น (3)|" & _
                                                Format_Money(str(tmpSumO1 + tmpSumP1)) & "|" & Format_Money(str(tmpSumO2 + tmpSumP2)) & "|" & _
                                                Format_Money(str(tmpSumO3 + tmpSumP3)) & "|" & Format_Money(str(tmpSumO4 + tmpSumP4)) & "|" & _
                                                Format_Money(str(tmpSumO5 + tmpSumP5)) & "|" & Format_Money(str(tmpSumO6 + tmpSumP6)) & "|"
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
            
             strPrint = "|รวมงบลงทุนผลผลิตทั้งสิ้น (4)|" & _
                                                Format_Money(str(tmpSumI1)) & "|" & Format_Money(str(tmpSumI2)) & "|" & _
                                                Format_Money(str(tmpSumI3)) & "|" & Format_Money(str(tmpSumI4)) & "|" & _
                                                Format_Money(str(tmpSumI5)) & "|" & Format_Money(str(tmpSumI6)) & "|"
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
            
             strPrint = "|รวมงบลงทุนอื่นผลผลิตทั้งสิ้น (5)|" & _
                                                Format_Money(str(tmpSumH1)) & "|" & Format_Money(str(tmpSumH2)) & "|" & _
                                                Format_Money(str(tmpSumH3)) & "|" & Format_Money(str(tmpSumH4)) & "|" & _
                                                Format_Money(str(tmpSumH5)) & "|" & Format_Money(str(tmpSumH6)) & "|"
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
            
             strPrint = "|รวมงบรายจ่ายอื่นผลผลิตทั้งสิ้น (6)|" & _
                                                Format_Money(str(tmpSumE1)) & "|" & Format_Money(str(tmpSumE2)) & "|" & _
                                                Format_Money(str(tmpSumE3)) & "|" & Format_Money(str(tmpSumE4)) & "|" & _
                                                Format_Money(str(tmpSumE5)) & "|" & Format_Money(str(tmpSumE6)) & "|"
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
            
             strPrint = "|รวมงบโครงการทั้งสิ้น =(3)+(4)+(5)+(6)|" & _
                                                Format_Money(tmpSumO1 + tmpSumP1 + tmpSumI1 + tmpSumH1 + tmpSumE1) & "|" & Format_Money(tmpSumO2 + tmpSumP2 + tmpSumI2 + tmpSumH2 + tmpSumE2) & "|" & _
                                                Format_Money(tmpSumO3 + tmpSumP3 + tmpSumI3 + tmpSumH3 + tmpSumE3) & "|" & Format_Money(tmpSumO4 + tmpSumP4 + tmpSumI4 + tmpSumH4 + tmpSumE4) & "|" & _
                                                Format_Money(tmpSumO5 + tmpSumP5 + tmpSumI5 + tmpSumH5 + tmpSumE5) & "|" & Format_Money(tmpSumO6 + tmpSumP6 + tmpSumI6 + tmpSumH6 + tmpSumE6) & "|"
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
             
             iHeader = iHeader + 1
             If i <> mCArray.ItemCount Then .NewPage
             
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
   Dim lngYear As Long
   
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

'      Call .AddTable("^100|" & VSP_NEW_LINE, "", "รายงานผลการใช้จ่ายเงินนอกงบประมาณประเภททุนหมุนเวียนที่ขอประมาณการรายจ่ายกับกระทรวงการคลัง|" & VSP_NEW_LINE, pCol())
'
      If val(mParam("BUDGET_MONTH")) >= 10 Then
         lngYear = val(mParam("BUDGET_YEAR")) - 1
      Else
         lngYear = val(mParam("BUDGET_YEAR"))
      End If
'
'      .StartTable
'      Call .AddTable("^28|^44|>28|" & VSP_NEW_LINE, "", "|ประจำเดือน " & LongMonthTH(mParam("BUDGET_MONTH")) & str(lngYear) & " ปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") & "|" & VSP_NEW_LINE, pCol())
'
'      Call .TableCell(False, tcFontBold, 1, 3)
'      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
'      Call .AddTable("^100|" & VSP_NEW_LINE, "", "ชื่อทุน เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|" & VSP_NEW_LINE, pCol())
      sHeader1 = "รายงานผลการใช้จ่ายเงินนอกงบประมาณประเภททุนหมุนเวียนที่ขอประมาณการรายจ่ายกับกระทรวงการคลัง"
      sHeader2 = "ประจำเดือน " & LongMonthTH(mParam("BUDGET_MONTH")) & str(lngYear) & " ปีงบประมาณ " & mParam("BUDGET_YEAR")
      sHeader3 = "ชื่อทุน เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"

      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<0|^100|>0;", fmtHeader3:="<20|^60|>20;")
      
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
   Dim strYear As String
   
   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      tbdTemp = .TableBorder
      fbTemp = .FontBold
      
      i = iHeader
      
      'Header --------------------------------------------------------------------------------
      .TableBorder = tbNone
      .FontBold = True
      strPrint = "ส่วนราชการ / รัฐวิสาหกิจเจ้าสังกัด " & mParam(FC_REPORT_OWNER_NAME) & "|ชื่อผู้รายงาน " & mParam(FC_REPORTER_NAME) & "|ตำแหน่ง " & mParam(FC_REPORTER_POS)
      Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
      strPrint = "วัน / เดือน / ปี ที่รายงาน " & ThaiLongDate(mParam(FC_REPORT_DATE)) & "|หน่วยงาน " & mParam(FC_REPORTER_ORG) & "|ส่วน / กอง / สำนัก " & mParam(FC_REPORTER_DIV)
      Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
      strPrint = "|โทรศัพท์ " & mParam(FC_REPORTER_TEL) & "|โทรสาร " & mParam(FC_REPORTER_FAX)
      Call .AddTable_MAdj("<30|<30|<40" & VSP_NEW_LINE, strPrint, pCol(), "")
      strPrint = "|||||||||หน่วย:บาท|"
      Call .AddTable_MAdj("0|<36|>20|>20|>20|>22|>20|>20|>20|^22" & VSP_NEW_LINE, strPrint, pCol(), "")
      
      'Table ------------------------------------------------------------------------------------
      .TableBorder = tbColumns
      .FontBold = True
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 2, 8)
      
      If val(mParam("BUDGET_MONTH")) >= 10 Then
         strYear = Right$(Trim$(str(val(mParam("BUDGET_YEAR")) - 1)), 2)
      Else
         strYear = Right$(mParam("BUDGET_YEAR"), 2)
      End If
      strPrint = "|รายการ|ยอดสะสมยกมา|รายจ่ายของเดือน " & ShortMonthTH(mParam("BUDGET_MONTH")) & " " & strYear & "|ยอดสะสมยกไป"
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 3, 8)
      strPrint = "||แผน|ผล|แผน|ผล|แผน|ผล"
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pCol(), "")
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 2, 8)
      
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
