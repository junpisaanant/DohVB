VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF101"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCF101"
Private Const SCREEN_ID = "ACCF101"
Private Const TITLE_NAME = "บัญชีเงินขายบิลประจำปี"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private DETAIL_FORMAT2 As String '= "^!10|^!50|<!20|^!20;"
Private DETAIL_FORMAT3 As String '= "^!10|^!50|<!20|^!20;"
Private APPR_NAME_FORMAT  As String

Private mCArray As CgrdArray
Private mCArray_Detail As CgrdArray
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
Dim stmp As String
Private mCollection As Collection
Dim sACCOUNT_SUBCODE As String
Dim sFUND_CODE As String

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer

Private Enum GCOL
   ORG_ID
   ORG_FULLCODE
   Org_name
   AGENT
   FINANCE_PLACE
   AREA_CODE
   Org_code
   count
End Enum

Private Enum GCOL_DET
   ORG_ID
   BUDGET_TYPE
   EXP_GROUP_ID
   EXP_GROUP_NAME
   FROM_MIS_FLAG
   EXP_NAME
   BUDGET_AMT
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
Dim cls2 As clsPipeData
Dim Rowcount As Long
Dim rowCount2 As Long
Dim tmpArray As CgrdArray
Dim tmpArray2 As CgrdArray
Dim sBGtype As String

GetData = False

   Set mCArray_Detail = New CgrdArray
   Set mCArray = New CgrdArray
   Call mCArray.Init(GCOL.count)
   Call mCArray_Detail.Init(GCOL_DET.count)
   Set cls = New clsPipeData
   Set mCollection = New Collection
   Set tmpArray2 = New CgrdArray
   
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_NO", mParam("SEND_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COND_TYPE", mParam("COND_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCF101", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sACCOUNT_SUBCODE = mParam(FC_RPT_NAME_ACCOUNT_SUBCODE) 'SASDGetValue(gSaSc, rcode, "ACCOUNT_SUBCODE")
   sFUND_CODE = mParam(FC_RPT_NAME_FUND_CODE) 'SASDGetValue(gSaSc, rcode, "FUND_CODE")
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Rowcount = Val(SASDGetValue(gSaSc, rcode, "HEADER_OF_ORG_ROW_COUNT"))
   Call cls.Init(gSaSc, RowPipe, Rowcount, GCOL.count, rcode)
   
   For i = 0 To Rowcount - 1
      ReDim pData(0 To GCOL.count) As String
      Call cls.SetValue(i, "HEADER")
      
      pData(GCOL.ORG_ID) = cls.GetValue(i)
      pData(GCOL.ORG_FULLCODE) = cls.GetValue(i)
      pData(GCOL.Org_name) = cls.GetValue(i)
      pData(GCOL.AGENT) = cls.GetValue(i)
      pData(GCOL.FINANCE_PLACE) = cls.GetValue(i)
      pData(GCOL.AREA_CODE) = cls.GetValue(i)
      pData(GCOL.Org_code) = cls.GetValue(i)
      
      mCArray.Add pData
      
      ReDim pData(GCOL_DET.count) As String
      ReDim pData(0 To GCOL_DET.count) As String
      rowCount2 = Val(SASDGetValue(gSaSc, rcode, " DETAIL_ROW_COUNT[" & i & "]"))
      Call cls2.Init(gSaSc, ColumnPipe, rowCount2, GCOL_DET.count, rcode)
      
      Call cls2.SetValue(GCOL_DET.ORG_ID, "ORG_ID[" & i & "]")
      Call cls2.SetValue(GCOL_DET.BUDGET_TYPE, "BUDGET_TYPE[" & i & "]")
      Call cls2.SetValue(GCOL_DET.EXP_GROUP_ID, "EXP_GROUP_ID[" & i & "]")
      Call cls2.SetValue(GCOL_DET.EXP_GROUP_NAME, "EXP_GROUP_NAME[" & i & "]")
      Call cls2.SetValue(GCOL_DET.FROM_MIS_FLAG, "FROM_MIS_FLAG[" & i & "]")
      Call cls2.SetValue(GCOL_DET.EXP_NAME, "EXP_NAME[" & i & "]")
      Call cls2.SetValue(GCOL_DET.BUDGET_AMT, "BUDGET_AMT[" & i & "]")
      
      Set tmpArray = New CgrdArray
      Call tmpArray.Init(GCOL_DET.count)
      
      Set tmpArray2 = New CgrdArray
      Call tmpArray2.Init(GCOL_DET.count)
      
      For j = 0 To rowCount2 - 1
         pData(GCOL_DET.ORG_ID) = cls2.GetValue(GCOL_DET.ORG_ID)
         pData(GCOL_DET.BUDGET_TYPE) = cls2.GetValue(GCOL_DET.BUDGET_TYPE)
         pData(GCOL_DET.EXP_GROUP_ID) = cls2.GetValue(GCOL_DET.EXP_GROUP_ID)
         pData(GCOL_DET.EXP_GROUP_NAME) = cls2.GetValue(GCOL_DET.EXP_GROUP_NAME)
         pData(GCOL_DET.FROM_MIS_FLAG) = cls2.GetValue(GCOL_DET.FROM_MIS_FLAG)
         pData(GCOL_DET.EXP_NAME) = cls2.GetValue(GCOL_DET.EXP_NAME)
         pData(GCOL_DET.BUDGET_AMT) = cls2.GetValue(GCOL_DET.BUDGET_AMT)
         tmpArray.Add pData
         ReDim pData(0 To GCOL_DET.count) As String
      Next j
      
      If j = 0 Then tmpArray.Add pData
      
      Call CloneMarray(tmpArray, tmpArray2)
      mCollection.Add tmpArray2
   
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

Private Sub PrintCondition(ByVal pOrgName As String, ByVal pOrgCode As String, _
                           ByVal pAgent As String, ByVal pFinancePlace As String, _
                           ByVal pAreaCode As String)
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim mCol() As Long
Dim strPrint As String
Dim strFormat As String

   With mvsp

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      
      .StartTable
      
            .TableBorder = tbNone
            strPrint = "หน่วยงาน|: " & pOrgName & "|รหัสหน่วยงาน|: " & pOrgCode & "|"
            Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, mCol(), "")
            
            strPrint = "ผู้เบิกจ่ายเงิน|: " & pAgent & "|||"
            Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, mCol(), "")
            
            strPrint = "เบิกจ่ายที่คลัง|: " & pFinancePlace & "|รหัสเขตท้องที่|: " & pAreaCode & "|"
            Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, mCol(), "")
      
            Call .TableCell(True, tcFontBold, 1, 1, 1, 1): Call .TableCell(True, tcFontBold, 1, 3, 1, 3)
            Call .TableCell(True, tcFontBold, 2, 1, 2, 1)
            Call .TableCell(True, tcFontBold, 3, 1, 3, 1): Call .TableCell(True, tcFontBold, 3, 3, 3, 3)
         
      .EndTable
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   Err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim j As Long
Dim strPrint As String
Dim pcol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim count As Long
Dim tmpBG As String
Dim tmpVoucher As String
Dim Psum As Double
Dim Osum As Double
Dim Tsum As Double
Dim fb As Long
Dim dblTextHeight As Double
Dim dblTmpY As Double
Dim bFirstLine As Boolean
Dim iMisCnt As Integer
Dim blnFirstMis As Boolean


   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "20|50|15|15;"
   COLUMN_FORMAT2 = "^20|^50|^30;"
   APPR_NAME_FORMAT = "^50|^50;"
   
   DETAIL_FORMAT = "<20|<50|>!30;"
   DETAIL_FORMAT2 = "^70|>!30;"
   DETAIL_FORMAT3 = "^20|!80;"

   With mvsp
   
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      iHeader = 1
      
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbColumns
         count = 1
         
         For i = 1 To mCArray.ItemCount
            .TableBorder = tbColumns
            Psum = 0
            Call CloneMarray(mCollection(i), mCArray_Detail)
            
            bFirstLine = False
            iMisCnt = 0
            blnFirstMis = False
            For j = 1 To mCArray_Detail.ItemCount
               tmpBG = mCArray_Detail(j, GCOL_DET.BUDGET_TYPE)
               
               If tmpBG <> mCArray_Detail(j - 1, GCOL_DET.BUDGET_TYPE) Then
                  bFirstLine = True
                  blnFirstMis = True
                  iMisCnt = 0
               End If
               If mCArray_Detail(j, GCOL_DET.EXP_GROUP_ID) <> mCArray_Detail(j - 1, GCOL_DET.EXP_GROUP_ID) Then
                  blnFirstMis = True
                  iMisCnt = 0
               End If
               
               If tmpBG = CONST_BUDGET_TYPE_P And mCArray_Detail(j - 1, GCOL_DET.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
                  tmpBG = ""
               ElseIf tmpBG = CONST_BUDGET_TYPE_O And mCArray_Detail(j - 1, GCOL_DET.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                  If bFirstLine Then
                     tmpBG = "ค่าตอบแทน ใช้สอยและวัสดุ"
                     bFirstLine = False
                  Else
                     tmpBG = ""
                  End If
               ElseIf tmpBG = CONST_BUDGET_TYPE_I And mCArray_Detail(j - 1, GCOL_DET.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
                  tmpBG = ""
               End If
               
               If tmpBG = CONST_BUDGET_TYPE_P Then
                  tmpBG = CONST_TEXT_BUDGET_TYPE_P
               ElseIf tmpBG = CONST_BUDGET_TYPE_O Then
                  tmpBG = CONST_TEXT_BUDGET_TYPE_O
                  bFirstLine = True
               ElseIf tmpBG = CONST_BUDGET_TYPE_I Then
                  tmpBG = CONST_TEXT_BUDGET_TYPE_I
               End If
               
               If mCArray_Detail(j, GCOL_DET.FROM_MIS_FLAG) = "Y" Then
                  If blnFirstMis Then
                     strPrint = tmpBG & "|" & "ค่าวัสดุเครื่องจักรกล" & "|" & "" & "|;"
                     
                     dblTextHeight = 0
                     Call CalTable(mvsp, pcol, DETAIL_FORMAT, strPrint, dblTextHeight)
                     If Not CheckNotExceedPage(mvsp, dblTextHeight) Then
                        Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
                        .NewPage
                     End If
                     
                     dblTmpY = .currentY
                     If tmpBG = "" Or Not bFirstLine Then
                        Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 2, 3)
                     Else
                        Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
                        If j <> 1 Then
                           Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 2, dblTmpY, .currentY)
                           Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 3, dblTmpY, .currentY)
                           Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 4, dblTmpY, .currentY)
                        End If
                     End If
                     
                     .StartTable
                        Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pcol(), "0.9|0|0")
                        Call .TableCell(True, tcFontBold, 1, 1)
                     .EndTable
                     
                     Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 1, dblTmpY, .currentY)
                     
                     tmpBG = ""
                     blnFirstMis = False
                  End If
                  
                  iMisCnt = iMisCnt + 1
                  strPrint = tmpBG & "|" & Space$(6) & iMisCnt & ". " & mCArray_Detail(j, GCOL_DET.EXP_NAME) & "|" & Format_Money(mCArray_Detail(j, GCOL_DET.BUDGET_AMT)) & "|;"
               Else
                  strPrint = tmpBG & "|" & mCArray_Detail(j, GCOL_DET.EXP_NAME) & "|" & Format_Money(mCArray_Detail(j, GCOL_DET.BUDGET_AMT)) & "|;"
               End If
               
               
               dblTextHeight = 0
               Call CalTable(mvsp, pcol, DETAIL_FORMAT, strPrint, dblTextHeight)
               If Not CheckNotExceedPage(mvsp, dblTextHeight) Then
               Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
                  .NewPage
               End If
               
               If j = mCArray_Detail.ItemCount Then
                  Call CalSummary(mvsp, dblTextHeight, Psum)
                  Call CalSignPart(mvsp, dblTextHeight)
                  
                  If Not CheckNotExceedPage(mvsp, dblTextHeight) Then
                     Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
                     .NewPage
                  End If
               End If
               
               dblTmpY = .currentY
               If tmpBG = "" Or Not bFirstLine Then
                  Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 2, 3)
               Else
                  Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
                  If j <> 1 Then
'                     .FreeLine
                     Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 2, dblTmpY, .currentY)
                     Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 3, dblTmpY, .currentY)
                     Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 4, dblTmpY, .currentY)
                  End If
               End If
               
               .StartTable
                  Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pcol(), "0.9|0|0")
                  Call .TableCell(True, tcFontBold, 1, 1)
               .EndTable
               
               Psum = Psum + mCArray_Detail(j, GCOL_DET.BUDGET_AMT)
               Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 1, dblTmpY, .currentY)
            Next j
            
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
            
            dblTmpY = .currentY
            .StartTable
            Call .AddTable(DETAIL_FORMAT, "", "รวมทั้งสิ้น||" & Format_Money(str(Psum)) & "|;", pcol())
            Call .TableCell(2, tcColSpan, 1, 1, 1, 2)
            Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 1, 2)
            Call .TableCell(True, tcFontBold, 1, 1, 1, 3)
            .EndTable
            
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT2, 1, 2)
            Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT2, 1, dblTmpY, .currentY)
            
            .TableBorder = tbNone
            dblTmpY = .currentY
            .StartTable
            Call .AddTable(DETAIL_FORMAT3, "", "(ตัวอักษร)|เงิน" & ConvertNumtoString(Psum) & "บาทถ้วน|;", pcol())
            Call .TableCell(True, tcFontBold, 1, 1, 1, 2)
            .EndTable
            
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
            Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 1, dblTmpY, .currentY)
            
            Call PrintApproveName
            
            iHeader = iHeader + 1
            If i <> mCArray.ItemCount Then .NewPage

         Next i
         
      .EndDoc
         
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_EndPage()
   'Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   
   With mvsp
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง รหัส " & sFUND_CODE & "/" & sACCOUNT_SUBCODE & "|;", pcol())
      Call .AddTable("^100|;", "", "บัญชีเงินขายบิลประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & "|;", pcol())
      
      .FontSize = G_FONTSIZEHEADER - 2
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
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
   Dim fb As Boolean
   Dim strPrint  As String
   Dim sTableHead As String
   
   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = True
      
      tbdTemp = mvsp.TableBorder
      i = iHeader
      
      .TableBorder = tbNone
      PrintCondition mCArray(i, GCOL.Org_name), mCArray(i, GCOL.Org_code), _
                  mCArray(i, GCOL.AGENT), mCArray(i, GCOL.FINANCE_PLACE), _
                  mCArray(i, GCOL.AREA_CODE)
      
'      .FreeLine
      
      .TableBorder = tbAll
      fb = .FontBold
      .FontBold = True
      Call .AddTable(COLUMN_FORMAT2, "", "งบประมาณ|รายการ|จำนวนเงิน (บาท)|;", pcol())
      .FontBold = fb
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintApproveName(Optional ByVal pBlnPrintAtFootPage As Boolean = False)
On Error GoTo ErrHandle
   Dim strPrint1 As String
   Dim strPrint2 As String
   Dim strPrint3 As String
   Dim strAdjFormat As String
   Dim pcol() As Long
   Dim dblTextHeight As Double
   Dim iEmptyRow As Integer
   Dim i As Integer
   
   strPrint1 = "|;"
   If mParam(FC_APPROVE_NAME_1) <> "" Then
      strPrint2 = "(" & mParam(FC_APPROVE_NAME_1) & ")|"
   Else
      strPrint2 = "(" & Space(20) & ")|"
   End If
   If mParam(FC_APPROVE_NAME_2) <> "" Then
      strPrint2 = strPrint2 & "(" & mParam(FC_APPROVE_NAME_2) & ");"
   Else
      strPrint2 = strPrint2 & "(" & Space(20) & ");"
   End If
   strPrint3 = mParam(FC_APPROVE_POS_1) & "|" & mParam(FC_APPROVE_POS_2) & ";"
   
   iEmptyRow = 3
   strAdjFormat = "0.9|0.9"
   
   i = 0
   Do
      dblTextHeight = 0
      Call CalSignPart(mvsp, dblTextHeight, False)
            
      If CheckNotExceedPage(mvsp, dblTextHeight) Then
         Call mvsp.AddTable_MAdj(APPR_NAME_FORMAT, strPrint1, pcol(), strAdjFormat)
      Else
         Exit Do
      End If
       
      i = i + 1
      If Not pBlnPrintAtFootPage Then
         If i = iEmptyRow Then
            Exit Do
         End If
      End If
   Loop
   
'   dblTextHeight = 0
'   Call CalSignPart(mvsp, dblTextHeight, False)
'   If Not CheckNotExceedPage(mvsp, dblTextHeight) Then
'      mvsp.NewPage
'   End If
      
   Call mvsp.AddTable_MAdj(APPR_NAME_FORMAT, strPrint2, pcol(), strAdjFormat)
   Call mvsp.AddTable_MAdj(APPR_NAME_FORMAT, strPrint3, pcol(), strAdjFormat)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintApproveName")
   Err.Raise gErrhandler.LastErrNo, "PrintApproveName", gErrhandler.LastErrMsg
End Sub

Private Sub CalSignPart(ByVal pVSP As SVSP, ByRef ptxtHeight As Double, Optional ByVal pBlnEmptyLine As Boolean = True)
On Error GoTo ErrHandle
   Dim strFormat As String
   Dim strPrint As String
   Dim pcol() As Long

'   ptxtHeight = 0
   With pVSP
      strFormat = "^50|^50;"
      If pBlnEmptyLine Then
         strPrint = "|;"
         Call CalTable(pVSP, pcol, strFormat, strPrint, ptxtHeight)
      End If
      If mParam(FC_APPROVE_NAME_1) <> "" Then
         strPrint = "(" & mParam(FC_APPROVE_NAME_1) & ")|"
      Else
         strPrint = "(" & Space(20) & ")|"
      End If
      If mParam(FC_APPROVE_NAME_2) <> "" Then
         strPrint = strPrint & "(" & mParam(FC_APPROVE_NAME_2) & ");"
      Else
         strPrint = strPrint & "(" & Space(20) & ");"
      End If
      Call CalTable(pVSP, pcol, strFormat, strPrint, ptxtHeight)
      strPrint = mParam(FC_APPROVE_POS_1) & "|" & mParam(FC_APPROVE_POS_2) & ";"
      Call CalTable(pVSP, pcol, strFormat, strPrint, ptxtHeight)
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalSignPart")
   Err.Raise gErrhandler.LastErrNo, "CalSignPart", gErrhandler.LastErrMsg
End Sub

Private Sub CalSummary(ByVal pVSP As SVSP, ByRef ptxtHeight As Double, Optional ByVal pSumAmt As Double = 1)
On Error GoTo ErrHandle
   Dim strFormat As String
   Dim strPrint As String
   Dim pcol() As Long
   
   Dim blnTmpFontBold As Boolean

'   ptxtHeight = 0
   With pVSP
      blnTmpFontBold = .FontBold
      
      pVSP.FontBold = True
      strFormat = "<20|<50|>!30;"
      strPrint = "รวมทั้งสิ้น||" & Format_Money(CStr(pSumAmt)) & "|;"
      Call CalTable(pVSP, pcol, strFormat, strPrint, ptxtHeight)
      strFormat = "^20|!80;"
      strPrint = "(ตัวอักษร)|เงิน" & ConvertNumtoString(pSumAmt) & "บาทถ้วน|;"
      Call CalTable(pVSP, pcol, strFormat, strPrint, ptxtHeight)
      
      .FontBold = blnTmpFontBold
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalSummary")
   Err.Raise gErrhandler.LastErrNo, "CalSummary", gErrhandler.LastErrMsg
End Sub
