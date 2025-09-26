VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF105"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF105"
Private Const SCREEN_ID = "EMSF105"
Private Const TITLE_NAME = "รายงานผลการตรวจสอบสภาพเครื่องจักรกลระหว่างปีงบประมาณ "
Private Const TITLE_NAME2 = "ครั้งที่ "
Private Const C_ORIENTATION = orLandscape

Private Const FOOTER_HEI As Double = 3600
Private Const C_HEAD_FILE_FORMAT As String = "<20|^55|>25;"

                                       '   1  2   3   4    5  6   7  8  9  10  11
 Private Const COLUMN_FORMAT  As String = "^4|^11|^6| ^11|^10|^11|^5|^7|^6|^19|^10;"
                                       '   1   2  3   4   5  6  7  8  9 10  11 12 13 14
 Private Const COLUMN_FORMAT1  As String = "^4|^11|^6|^11|^10|^5|^6|^5|^7|^6|^6|^5|^8|^10;"
  Private Const DETAIL_FORMAT  As String = "^4|^11|^6|<11|<10|^5|^6|^5|>7|^6|^6|^5|^8|<10;"
              Private Const SUMTOTAL_FORMAT  As String = ">42|^5|^6|^5|>7|^6|^6|^5|^8|<10;"


Private Const CONST_ADJ_Y = 100

Private Const CONST_COL_COUNT = 11
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_COMM1_NAME = 3
Private Const CONST_COMM1_POS = 4
Private Const CONST_COMM2_NAME = 5
Private Const CONST_COMM2_POS = 6
Private Const CONST_COMM3_NAME = 7
Private Const CONST_COMM3_POS = 8
Private Const CONST_AUDIT_DATE_FROM = 9
Private Const CONST_AUDIT_DATE_TO = 10

Private Const CONST_COL_COUNT2 = 15
Private Const CONST_ORG_ID2 = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_F_DOH_NO = 2
Private Const CONST_CHASSIS_NUM = 3
Private Const CONST_ENGINE_CUR_NUM = 4
Private Const CONST_EQ_STATUS = 5
Private Const CONST_EQ_STATUS_LOST = 6
Private Const CONST_RENT_LATEST_DATE = 7
Private Const CONST_JN2_DOC_DATE = 8
Private Const CONST_EQ_IND_ID = 9
Private Const CONST_EQ_IND_DATE = 10
Private Const CONST_FLAG_OPINION = 11
Private Const CONST_REMARK = 12
Private Const CONST_METER = 13
Private Const CONST_ORG_CODE2 = 14


Private Const COUNT_SUM = 11
Private Const SUM_STATUS = 0
Private Const SUM_STATUS_LOST = 1
Private Const SUM_INDEX0 = 2
Private Const SUM_INDEX1 = 3
Private Const SUM_INDEX2 = 4
Private Const SUM_INDEX3 = 5
Private Const SUM_INDEX4 = 6
Private Const SUM_INDEX5 = 7
Private Const SUM_COMMENT1 = 8
Private Const SUM_COMMENT2 = 9
Private Const SUM_COMMENT3 = 10



Private mArray As CgrdArray
Private mArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Private OldOrg_ID As String
Private OldOrg_CODE As String
Private OldOrg_NAME As String
Dim RowCount As Long
Dim Rowcount2 As Long
Dim rcode As Long
Dim pData() As String
Dim mSumTotal() As Long
Dim strPrint As String
Dim pDataReturn() As String
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim Row_index As Long
Dim pCol() As Long
Dim flgsave_pr_Head As Boolean
Dim mIndex As Long
Dim tot_Record As Long
'Dim flag_last_rec As Boolean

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
   Set mArray = Nothing
   Set mArray2 = Nothing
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

   Set mArray = New CgrdArray
   Set mArray2 = New CgrdArray
   
   
   If Not Operate(errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   Previews = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strOrgdesc As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
         
       strOrgdesc = OldOrg_NAME & "  รหัส  " & Format_Org(OldOrg_CODE)
      ' ROW 1
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDHEADER
      .TextAlign = taLeftTop
      .Text = gCurrBudgetEquipDesc
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      .TextAlign = taCenterTop
      .Text = TITLE_NAME & mParam("BUDGET_YEAR") & "  " & TITLE_NAME2 & mParam("AUDIT_NO") & vbCrLf
      'ROW 2

      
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
Dim dblLastY As Double
Dim lpos() As Long
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim m_Y2 As Double
Dim a As Long

   If Not mblnPrintHeader Then Exit Sub
   
      mVSP.FontName = G_FONTNAMEHEADER
      mVSP.FontSize = 12 'G_FONTSIZEHEADER
      mVSP.FontBold = G_FONTBOLDHEADER
      tbdTemp = mVSP.TableBorder
      dblLastY = mVSP.currentY

      Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 11)
      
      '///////////////////////////////
      
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "ราย|หมายเลขรหัสกรม|รหัสศูนย์|หมายเลขคัชซีส์|หมายเลข|ผลการตรวจสอบ|สภาพ|มิเตอร์|วันที่|ความเห็นของคณะกรรมการ|หมายเหตุ (กรณี;"
      Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol())
      m_Y2 = mVSP.currentY
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 6, 6)
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 10, 10)
      m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos())
      
      sTableHead = "การ||เครื่อง|(หมายเลขตัวรถ)|เครื่องยนต์|มีอยู่|วันที่ใช้งาน|เป็น||ตรวจ|สมควร|สมควร|หมดความ|ได้รับเครื่องจักร;"
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())
      
      sTableHead = "ที่||จักรกล|||จริงระบุ|ครั้ง|ดัชนี|||เก็บ/ซ่อม|จำหน่าย|จำเป็นสมควร|ใหม่ในปีงบประมาณ;"
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())
      
      sTableHead = "|||||สถานะ|สุดท้าย||||ไว้ใช้งาน||โอนให้|ที่ผ่านมา) ให้ระบุ;"
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())
      
      sTableHead = "||||||||||||หน่วยงานอื่น|วันที่ได้รับด้วย;"
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())


      For a = 1 To 11
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, a, mVSP.currentY, dblLastY)
      Next a
      
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, dblLastY)
    
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 6, mVSP.currentY, m_Y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 7, mVSP.currentY, m_Y2)

      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 11, mVSP.currentY, m_Y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 12, mVSP.currentY, m_Y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 13, mVSP.currentY, m_Y2)
      Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 10)
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim strSOption As String
Dim pSASD As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim lngRowCount2 As Long, lngColCount2 As Long
Dim pData2() As String, pDataReturn2() As String
Dim i, j As Long
Dim sAuditType As String
   GetData = False
   
   sAuditType = "B"
   
   pSASD = gSaSc.SASDAlloc
    
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", sAuditType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", mParam("AUDIT_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSF104", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode, errcode) Then
      If errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If


   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   

   lngRowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   lngColCount2 = val(SASDGetValue(gSaSc, rcode, "COL_COUNT_2"))
   ReDim pDataReturn2(0 To lngColCount2 - 1) As String
   ReDim pData2(0 To CONST_COL_COUNT2 - 1) As String
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT_2")
   Rowcount2 = val(sData)
   
   Set mArray = New CgrdArray
   Set mArray2 = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray2.init (CONST_COL_COUNT2)
   mArray.Clear
   mArray2.Clear
      For i = 0 To RowCount - 1
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         pData(CONST_ORG_ID) = pDataReturn(CONST_ORG_ID)
         pData(CONST_ORG_CODE) = pDataReturn(CONST_ORG_CODE)
         pData(CONST_ORG_NAME) = pDataReturn(CONST_ORG_NAME)
         
         pData(CONST_COMM1_NAME) = pDataReturn(CONST_COMM1_NAME)
         pData(CONST_COMM1_POS) = pDataReturn(CONST_COMM1_POS)
         pData(CONST_COMM2_NAME) = pDataReturn(CONST_COMM2_NAME)
         pData(CONST_COMM2_POS) = pDataReturn(CONST_COMM2_POS)
         pData(CONST_COMM3_NAME) = pDataReturn(CONST_COMM3_NAME)
         pData(CONST_COMM3_POS) = pDataReturn(CONST_COMM3_POS)
         pData(CONST_AUDIT_DATE_FROM) = pDataReturn(CONST_AUDIT_DATE_FROM)
         pData(CONST_AUDIT_DATE_TO) = pDataReturn(CONST_AUDIT_DATE_TO)
          mArray.Add pData()
      Next i
      
      OldOrg_CODE = mArray.data(1, CONST_ORG_CODE)
      OldOrg_NAME = mArray.data(1, CONST_ORG_NAME)

      For j = 0 To Rowcount2 - 1

         Call GetData_Record_Array_2(gSaSc, rcode, pDataReturn2, j)
         pData2(CONST_ORG_ID2) = pDataReturn2(CONST_ORG_ID2)
         pData2(CONST_DOH_NO) = pDataReturn2(CONST_DOH_NO) 'SASDGetValue_Array(gSASc, rcode, "DOH_NO", i)
         pData2(CONST_F_DOH_NO) = pDataReturn2(CONST_F_DOH_NO) 'SASDGetValue_Array(gSASc, rcode, "CHASSIS_NUM", i)
         pData2(CONST_CHASSIS_NUM) = pDataReturn2(CONST_CHASSIS_NUM) 'SASDGetValue_Array(gSASc, rcode, "ENGINE_NUM", i)
         pData2(CONST_ENGINE_CUR_NUM) = pDataReturn2(CONST_ENGINE_CUR_NUM) 'SASDGetValue_Array(gSASc, rcode, "ENGINE_CUR_NUM", i)
         pData2(CONST_EQ_STATUS) = pDataReturn2(CONST_EQ_STATUS) 'SASDGetValue_Array(gSASc, rcode, "EQ_STATUS", i)
         pData2(CONST_EQ_STATUS_LOST) = pDataReturn2(CONST_EQ_STATUS_LOST) 'SASDGetValue_Array(gSASc, rcode, "EQ_STATUS_LOST", i)
         pData2(CONST_RENT_LATEST_DATE) = pDataReturn2(CONST_RENT_LATEST_DATE) 'SASDGetValue_Array(gSASc, rcode, "RENT_LATEST_DATE", i)
         pData2(CONST_JN2_DOC_DATE) = pDataReturn2(CONST_JN2_DOC_DATE) 'SASDGetValue_Array(gSASc, rcode, "EQ_IND_ID", i)
         pData2(CONST_EQ_IND_ID) = pDataReturn2(CONST_EQ_IND_ID) 'SASDGetValue_Array(gSASc, rcode, "JN2_DOC_DATE", i)
         pData2(CONST_EQ_IND_DATE) = pDataReturn2(CONST_EQ_IND_DATE)
         pData2(CONST_FLAG_OPINION) = pDataReturn2(CONST_FLAG_OPINION) 'SASDGetValue_Array(gSASc, rcode, "FLAG_OPINION", i)
         pData2(CONST_REMARK) = pDataReturn2(CONST_REMARK) 'SASDGetValue_Array(gSASc, rcode, "REMARK", i)
         pData2(CONST_METER) = pDataReturn2(CONST_METER) 'SASDGetValue_Array(gSASc, rcode, "REMARK", i)
         pData2(CONST_ORG_CODE2) = pDataReturn2(CONST_ORG_CODE2)
         mArray2.Add pData2()

      Next j
      OldOrg_ID = mArray2.data(1, CONST_ORG_ID2)
      
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
   Operate = False
   
      If Not GetData(errcode) Then GoTo BEFORE_EXIT
      
      With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
      
      ReDim mSumTotal(SUM_STATUS To SUM_COMMENT3) As Long
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      For i = 1 To Rowcount2
         Row_index = Row_index + 1
         If i = 1 Then
            
            Call PrintDetail(i)
            tot_Record = tot_Record + 1
'*/==== other record===================================================
         Else
            If OldOrg_ID <> mArray2.data(i, CONST_ORG_ID2) Then
               
               For j = 1 To mArray.ItemCount
                  If mArray(j, CONST_ORG_ID) = mArray2(i, CONST_ORG_ID2) Then
                     OldOrg_ID = mArray2.data(i, CONST_ORG_ID2)
                     OldOrg_CODE = mArray.data(j, CONST_ORG_CODE)
                     OldOrg_NAME = mArray.data(j, CONST_ORG_NAME)
                     Exit For
                  End If
               Next j
               
               Call Print_sum
               tot_Record = 0
               Call Clear_sumTotal
               Row_index = 1
               .NewPage
            End If
         
         Call PrintDetail(i)
         tot_Record = tot_Record + 1
         End If

      Next i
      
      Call Print_sum
      .Text = "" & vbCrLf
      .TableBorder = tbNone
      If (.PageHeight - .currentY) - .MarginBottom > 2002 Then
         Call Print_Last
      Else
         .NewPage
         .Text = "" & vbCrLf
         Call Print_Last
      End If
      
      .EndDoc
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With
   
   
   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function



Private Sub PrintDetail(i As Long)
On Error GoTo ErrHandle

Dim strPrint As String
Dim strFormat As String
Dim txtHi As Double

            
            strPrint = Format(Row_index, "#,##0") & "|" & Format_DohId(mArray2(i, CONST_F_DOH_NO)) & _
                      "|" & mArray2(i, CONST_ORG_CODE2)
                      
            strPrint = strPrint & "|" & mArray2(i, CONST_CHASSIS_NUM) & "|" & mArray2(i, CONST_ENGINE_CUR_NUM) & _
                      "|" & mArray2(i, CONST_EQ_STATUS)
            
            strPrint = strPrint & "|" & ThaiDate_Shot(mArray2(i, CONST_RENT_LATEST_DATE)) & _
                      "|" & mArray2(i, CONST_EQ_IND_ID)
            
            
            If mArray2(i, CONST_EQ_STATUS_LOST) = "Y" Then
               mSumTotal(SUM_STATUS_LOST) = mSumTotal(SUM_STATUS_LOST) + 1
            ElseIf mArray2(i, CONST_EQ_STATUS_LOST) = "N" Then
               mSumTotal(SUM_STATUS) = mSumTotal(SUM_STATUS) + 1
            End If
            
            
            
            If mArray2(i, CONST_EQ_IND_ID) = 0 Then
               mSumTotal(SUM_INDEX0) = mSumTotal(SUM_INDEX0) + 1
            ElseIf mArray2(i, CONST_EQ_IND_ID) = 1 Then
               mSumTotal(SUM_INDEX1) = mSumTotal(SUM_INDEX1) + 1
            
            ElseIf mArray2(i, CONST_EQ_IND_ID) = 2 Then
               mSumTotal(SUM_INDEX2) = mSumTotal(SUM_INDEX2) + 1
            
            ElseIf mArray2(i, CONST_EQ_IND_ID) = 3 Then
               mSumTotal(SUM_INDEX3) = mSumTotal(SUM_INDEX3) + 1
            
            ElseIf mArray2(i, CONST_EQ_IND_ID) = 4 Then
               mSumTotal(SUM_INDEX4) = mSumTotal(SUM_INDEX4) + 1
            
            ElseIf mArray2(i, CONST_EQ_IND_ID) = 5 Then
               mSumTotal(SUM_INDEX5) = mSumTotal(SUM_INDEX5) + 1
            End If
            
            strPrint = strPrint & "|" & mArray2(i, CONST_METER) & _
                       "|" & ThaiDate_Shot(mArray2(i, CONST_EQ_IND_DATE))
            
            If mArray2(i, CONST_FLAG_OPINION) = "1" Then
               strPrint = strPrint & "|X||"
               mSumTotal(SUM_COMMENT1) = mSumTotal(SUM_COMMENT1) + 1
               
            ElseIf mArray2(i, CONST_FLAG_OPINION) = "2" Then
               strPrint = strPrint & "||X|"
               mSumTotal(SUM_COMMENT2) = mSumTotal(SUM_COMMENT2) + 1
               
            ElseIf mArray2(i, CONST_FLAG_OPINION) = "3" Then
               strPrint = strPrint & "|||X"
               mSumTotal(SUM_COMMENT3) = mSumTotal(SUM_COMMENT3) + 1
               
            Else
               strPrint = strPrint & "|||"
            End If
            
            strPrint = strPrint & "|" & mArray2(i, CONST_REMARK) & ";"
            
            txtHi = 0
            Call CalTable(mVSP, pCol(), DETAIL_FORMAT, strPrint, txtHi)
            
            If i = mArray2.ItemCount Then
               If mVSP.currentY + txtHi + 4700 > mVSP.PageHeight - mVSP.MarginBottom Then mVSP.NewPage
            End If

            Call mVSP.AddTable(DETAIL_FORMAT, "", strPrint, pCol(), , , , , , , True)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub Print_sum()
On Error GoTo ErrHandle
Dim strPrint As String
Dim tot As Long


   strPrint = "รวมทั้งสิ้นจำนวน" & Space$(2) & tot_Record & Space$(2) & "รายการ" & Space$(1) & _
              "||||||" & mSumTotal(SUM_COMMENT1) & _
              "|" & mSumTotal(SUM_COMMENT2) & "|" & mSumTotal(SUM_COMMENT3) & "|;"
              
          Call mVSP.AddTable(SUMTOTAL_FORMAT, "", strPrint, pCol())
' & mSumTotal(SUM_INDEX5) & _
'              "|" & mSumTotal(SUM_INDEX4) & "|" & mSumTotal(SUM_INDEX3) & _
'              "|" & mSumTotal(SUM_INDEX2) & "|" & mSumTotal(SUM_INDEX1) & _
'              "|" & mSumTotal(SUM_INDEX0)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_sum")
   Err.Raise gErrhandler.LastErrNo, "Print_sum", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_sumTotal()
On Error GoTo ErrHandle
      
      mSumTotal(SUM_STATUS) = 0
      mSumTotal(SUM_STATUS_LOST) = 0
      mSumTotal(SUM_INDEX5) = 0
      mSumTotal(SUM_INDEX4) = 0
      mSumTotal(SUM_INDEX3) = 0
      mSumTotal(SUM_INDEX2) = 0
      mSumTotal(SUM_INDEX1) = 0
      mSumTotal(SUM_INDEX0) = 0
      mSumTotal(SUM_COMMENT1) = 0
      mSumTotal(SUM_COMMENT2) = 0
      mSumTotal(SUM_COMMENT3) = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_sumTotal")
   Err.Raise gErrhandler.LastErrNo, "Clear_sumTotal", gErrhandler.LastErrMsg
End Sub



Private Sub Print_Last()
Dim strFormat As String
Dim strPrint As String
Dim strprint2 As String
Dim bufhight As Double
Dim tmpPen As Long
Dim y1 As Long
   With mVSP
      tmpPen = .penStyle
      bufhight = .currentY
   
      strFormat = "<20|<30|30|20;"


      strPrint = "สภาพดัชนี 0 เป็นจำนวน " & mSumTotal(SUM_INDEX0) & " คัน/เครื่อง" & "|" & _
                 "สภาพดัชนี 1 เป็นจำนวน " & mSumTotal(SUM_INDEX1) & " คัน/เครื่อง" & "|" & _
                 "สภาพดัชนี 2 เป็นจำนวน " & mSumTotal(SUM_INDEX2) & " คัน/เครื่อง" & "|" & _
                 "สภาพดัชนี 3 เป็นจำนวน " & mSumTotal(SUM_INDEX3) & " คัน/เครื่อง;"

                 
      strprint2 = "||" & _
                 "สภาพดัชนี 4 เป็นจำนวน " & mSumTotal(SUM_INDEX4) & " คัน/เครื่อง" & "|" & _
                 "สภาพดัชนี 5 เป็นจำนวน " & mSumTotal(SUM_INDEX5) & " คัน/เครื่อง;"
      Call NewPageIfOverFlow(strFormat, strPrint, strprint2)
      Call mVSP.AddTable(strFormat, "", strPrint, pCol(), , , , , False)
      Call mVSP.AddTable(strFormat, "", strprint2, pCol(), , , , , False)
      
        
      .Text = vbNewLine
      
      
      strPrint = "คำอธิบาย สถานะเครื่องจักรกล|สถานะ A = อยู่ระหว่างเช่าใช้งาน,|สถานะ B = อยู่ระหว่างซ่อมในโรงงาน,|สถานะ C = อยู่ระหว่างรอการเช่าใช้งาน;"
      strprint2 = "|สถานะ D = เสนออนุมัติจำหน่ายและรออนุมัติ,|สถานะ E = อนุมัติจำหน่ายแล้ว,|สถานะ F = อยู่ระหว่าง Lock เครื่องจักร;"
      Call NewPageIfOverFlow(strFormat, strPrint, strprint2)
      Call mVSP.AddTable(strFormat, "", strPrint, pCol(), , , , , False)
      Call mVSP.AddTable(strFormat, "", strprint2, pCol(), , , , , False)
      
      strPrint = "|สถานะ J = ซ่อมแต่ใช้งานได้||;"
      Call mVSP.AddTable(strFormat, "", strPrint, pCol(), , , , , False)
      
      strPrint = "|||;"
      Call mVSP.AddTable(strFormat, "", strPrint, pCol(), , , , , False)
      
      
      strFormat = ">20|^10|^5|^10|^5|^20|>5|^15|<10;"
      strPrint = "ทำการตรวจสอบวันที่|" & _
                  ThaiDate(mArray.data(1, CONST_AUDIT_DATE_FROM)) & _
                  "|เสร็จวันที่|" & ThaiDate(mArray.data(1, CONST_AUDIT_DATE_TO)) & _
                  "|||ลงชื่อ|" & _
                  "|ผู้ตรวจเครื่องจักรกล;"
                  
                  
      strprint2 = "||||||(|" & mArray.data(1, CONST_COMM1_NAME) & "|);"
      Call NewPageIfOverFlow(strFormat, strPrint, strprint2)
      Call .AddTable(strFormat, "", strPrint, pCol())
      
      .penStyle = psDot
      y1 = mVSP.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 4, 4)
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      
      Call .AddTable(strFormat, "", strprint2, pCol())

      .penStyle = psDot
      y1 = mVSP.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      


      strPrint = "||||||||;"
      Call .AddTable(strFormat, "", strPrint, pCol())
      

      strPrint = "||||||ลงชื่อ||ผู้ตรวจเครื่องจักรกล;"
      strprint2 = "||||||(|" & mArray.data(1, CONST_COMM2_NAME) & "|);"
      Call NewPageIfOverFlow(strFormat, strPrint, strprint2)
      Call .AddTable(strFormat, "", strPrint, pCol())
      
      .penStyle = psDot
      y1 = mVSP.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      
      Call .AddTable(strFormat, "", strprint2, pCol())

      .penStyle = psDot
      y1 = mVSP.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      
      strPrint = "||||||||;"
      Call .AddTable(strFormat, "", strPrint, pCol())
      

      strPrint = "||||||ลงชื่อ||ผู้ตรวจเครื่องจักรกล;"
      strprint2 = "||||||(|" & mArray.data(1, CONST_COMM3_NAME) & "|);"
      Call NewPageIfOverFlow(strFormat, strPrint, strprint2)
      Call .AddTable(strFormat, "", strPrint, pCol())
      
      .penStyle = psDot
      y1 = mVSP.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      Call .AddTable(strFormat, "", strprint2, pCol())


      .penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 8, 8)
      mVSP.currentY = y1
      mVSP.penStyle = tmpPen
      
      
      bufhight = bufhight - .currentY
      .penStyle = tmpPen
   End With
      
End Sub
Private Sub NewPageIfOverFlow(strFormat As String, strPrint As String, strprint2 As String)
Dim tmpFormat As String
'   Dim tmpH As Long
'   With mVSP
'         tmpFormat = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, pCol)
'         .CalcTable = tmpFormat & strprint & strprint2
'         If .currentY + .TextHei > .PageHeight - .MarginBottom Then
'             Call .NewPage
'            .Text = vbNewLine
'         End If
'   End With
BEFORE_EXIT:
End Sub


