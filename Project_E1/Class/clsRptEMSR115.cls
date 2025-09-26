VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR115"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR115"
Private Const SCREEN_ID = "EMSR115"
Private Const TITLE_NAME = "ส่วนบริหารเครื่องจักรกล สำนักเครื่องกลและสื่อสาร"
Private Const TITLE_NAME2 = "บัญชีรถที่"
Private Const TITLE_NAME3 = "แยกตามศูนย์เครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<20|^60|>20;"
Private Const C_HEAD_FILE_FORMAT_2 As String = "<30|^40|>30;"

Private Const COLUMN_FORMAT  As String = "^5|^12|^8|^8|^29|^29|^9;"
Private Const COLUMN_FORMAT1  As String = "^5|^12|^8|^8|^13|^16|^13|^16|>9;"
Private Const COLUMN_ORG_ID  As String = "<5|95;"
Private Const DETAIL_FORMAT  As String = "^5|^12|^8|^8|<13|<16|<13|<16|>9;"


Private Const CONST_COL_COUNT = 12
Private Const CONST_ORG_CODE = 0
Private Const CONST_Org_Name = 1
'Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 2
Private Const CONST_LICENSE_NUM = 3
Private Const CONST_LICENSE_DATE = 4
Private Const CONST_EQ_MAKE_NAME = 5
Private Const CONST_EQ_MODEL_NAME = 6
Private Const CONST_CHASSIS_NUM = 7
Private Const CONST_EN_MAKE_NAME = 8
Private Const CONST_EN_MODEL = 9
Private Const CONST_ENGINE_CUR_NUM = 10
Private Const CONST_COST = 11



Private mArray As CgrdArray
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
Private OldOrg_NAME As String
Private NextPage As Long
Private mIndex As Long
Dim Rowcount As Long
Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Private mOverlayY As Double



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

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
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

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
'   Previews = Operate(True, ErrCode)
   'for
      'getdata
      'printdata
      'sumdata
   
   Set mArray = New CgrdArray
   
   If Not Operate(Errcode) Then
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

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function






Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call PrintFooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
'   Dim strSortItem As String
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
      
      If Not flgsave_pr_Head Then   ' Check ให้ print ลง file
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      
      ' ======= Default Report Head  ================
      
      mOverlayY = .currentY
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMEDETAIL
      strDate = GetServerUserDate(True)

      Call PrintHeaderGlobal(mVSP, TITLE_NAME, TITLE_NAME2 & gStrReport114_115 & Space$(1) & TITLE_NAME3, "", , , "<10|^80|>10;")
      

      
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      If Not flgsave_pr_Head Then   ' Check ให้ print ลง file
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
      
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
      mVSP.FontSize = 14 'G_FONTSIZEHEADER
      mVSP.FontBold = G_FONTBOLDHEADER
      tbdTemp = mVSP.TableBorder
         
      mVSP.TableBorder = tbNone
      If OldOrg_ID <> "" Then
         sTableHead = "ศูนย์เครื่องจักรกล : " & Format_Org(OldOrg_ID) & Space$(1) & OldOrg_NAME & "|;"
         Call mVSP.AddTable("<100|;", "", sTableHead, pCol())
      End If
            
      mVSP.FontSize = 12
      dblLastY = mVSP.currentY
      
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 7)
      
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "ลำดับที่|หมายเลขรหัสกรม|เลขทะเบียน|วันจดทะเบียน|เครื่องจักร|เครื่องยนต์|ราคา;"
      Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol(), , , , , False)
      m_Y2 = mVSP.currentY
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 5, 6)
      m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos())
      sTableHead = "||||ยี่ห้อ|เลขตัวรถ|ยี่ห้อ|เลขเครื่องยนต์|;"
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol(), , , , , False)
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 7)
      For a = 1 To 7
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, a, mVSP.currentY, dblLastY)
      Next a
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, dblLastY)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 6, mVSP.currentY, m_Y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 8, mVSP.currentY, m_Y2)
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If mParam("ORG_ID") <> "" Then            'รหัสอ้างอิงหน่วยงาน
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   End If

   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_RepEMSR115", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_RepEMSR115" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      Call EndProgram
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_RepEMSR115", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode, Errcode) Then
      If Errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   lngColCount = val(SASDGetValue(gSaSc, rcode, COL_COUNT))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear
      
      For i = 0 To Rowcount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
'         pData(CONST_NO) = val(pData(CONST_NO)) + 1
         
         
         pData(CONST_ORG_CODE) = pDataReturn(CONST_ORG_CODE)
         pData(CONST_Org_Name) = pDataReturn(CONST_Org_Name)
         
         pData(CONST_DOH_NO) = Format_DohId(pDataReturn(CONST_DOH_NO))
         pData(CONST_LICENSE_NUM) = pDataReturn(CONST_LICENSE_NUM)
         pData(CONST_LICENSE_DATE) = ThaiDate(pDataReturn(CONST_LICENSE_DATE), False)
         pData(CONST_EQ_MAKE_NAME) = pDataReturn(CONST_EQ_MAKE_NAME)
         pData(CONST_EQ_MODEL_NAME) = pDataReturn(CONST_EQ_MODEL_NAME)
         pData(CONST_CHASSIS_NUM) = pDataReturn(CONST_CHASSIS_NUM)
         pData(CONST_EN_MAKE_NAME) = pDataReturn(CONST_EN_MAKE_NAME)
         pData(CONST_EN_MODEL) = pDataReturn(CONST_EN_MODEL)
         pData(CONST_ENGINE_CUR_NUM) = pDataReturn(CONST_ENGINE_CUR_NUM)
         pData(CONST_COST) = Format(pDataReturn(CONST_COST), "#,##0.00")
         
         mArray.Add pData()
         
      Next i
      OldOrg_ID = mArray(1, CONST_ORG_CODE)
      OldOrg_NAME = mArray(1, CONST_Org_Name)
      
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function




Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim strfontsize As String

   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub


Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim Row_id As Long
   Operate = False
   
      If Not GetData(Errcode) Then GoTo BEFORE_EXIT
      With mVSP
         .Orientation = C_ORIENTATION
         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT
         .MarginRight = G_MARGINRIGHT
         
         m_PWidth = mVSP.PageWidth
         m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
         flaglastrec = False
         flgsave_pr_Head = True
'/////////////////////////////////StartDoc//////////////////////////////////////
      
         .StartDoc
   
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         flgsave_pr_Head = False
         For i = 1 To Rowcount
            Row_id = Row_id + 1
            If i = 1 Then
               strprint = Row_id & "|" & mArray(i, CONST_DOH_NO) & "|" & _
                          mArray(i, CONST_LICENSE_NUM) & "|" & mArray(i, CONST_LICENSE_DATE) & "|" & _
                          mArray(i, CONST_EQ_MAKE_NAME) & "|" & _
                          mArray(i, CONST_CHASSIS_NUM) & "|" & mArray(i, CONST_EN_MAKE_NAME) & "|" & _
                          mArray(i, CONST_ENGINE_CUR_NUM) & "|" & _
                          mArray(i, CONST_COST) & ";"
               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
               
            Else
               If OldOrg_ID <> mArray(i, CONST_ORG_CODE) Then
                  OldOrg_ID = mArray(i, CONST_ORG_CODE)
                  OldOrg_NAME = mArray(i, CONST_Org_Name)
                  .NewPage
                  Row_id = 1
   
               End If
         
         
            .TableBorder = tbAll
            strprint = Row_id & "|" & mArray(i, CONST_DOH_NO) & "|" & _
                        mArray(i, CONST_LICENSE_NUM) & "|" & mArray(i, CONST_LICENSE_DATE) & "|" & _
                        mArray(i, CONST_EQ_MAKE_NAME) & "|" & _
                        mArray(i, CONST_CHASSIS_NUM) & "|" & mArray(i, CONST_EN_MAKE_NAME) & "|" & _
                        mArray(i, CONST_ENGINE_CUR_NUM) & "|" & _
                        mArray(i, CONST_COST) & ";"
             Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
            flgsave_pr_Head = True
            OldOrg_ID = mArray(i, CONST_ORG_CODE)
            OldOrg_NAME = mArray(i, CONST_Org_Name)
            
            End If
   
         Next i
         flaglastrec = True
         .EndDoc
         .TableBorder = tbNone
   '///////////////////////////////  EndDoc  ///////////////////////////////////
      End With
   
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)
   
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Function


