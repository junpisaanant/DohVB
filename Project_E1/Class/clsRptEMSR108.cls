VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR108"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR108"
Private Const SCREEN_ID = "EMSR108"
Private Const TITLE_NAME = "ส่วนบริหารเครื่องจักรกล สำนักเครื่องกลและสื่อสาร"
Private Const TITLE_NAME2 = "บัญชีรถตาม พ.ร.บ. รถยนต์"
Private Const TITLE_NAME3 = "แยกตามศูนย์เครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"

Private Const COLUMN_FORMAT  As String = "^5|^11|^7|^7|^27|^27|^8;"
Private Const COLUMN_FORMAT1  As String = "^5|^11|^7|^7|^12|^15|^12|^15|>8;"
Private Const COLUMN_ORG_ID  As String = "<5|87;"
Private Const DETAIL_FORMAT  As String = "^5|^11|^7|^7|<12|<15|<12|<15|>8;"


Private Const CONST_COL_COUNT = 12
'Private Const CONST_NO = 0
Private Const CONST_ORG_CODE = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_LICENSE_NUM = 3
Private Const CONST_LICENSE_DATE = 4
Private Const CONST_EQ_MAKE_NAME = 5
Private Const CONST_EQ_MODEL_NAME = 6
Private Const CONST_CHASSIS_NUM = 7
Private Const CONST_EN_MAKE_NAME = 8
Private Const CONST_EN_MODEL = 9
'Private Const CONST_ENGINE_CUR_NUM = 10
Private Const CONST_ENGINE_NUM = 10
Private Const CONST_COST = 11

'Private Const CONST_ORG_CODE = 11
'Private Const CONST_ORG_NAME = 12

Private mArrayRegType As CgrdArray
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
Private mConditionName As String
Private mLock As clsLockUI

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
   Set mArrayRegType = RHS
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

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(ErrCode As Long) As Boolean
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

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
'   Previews = Operate(True, ErrCode)
   'for
      'getdata
      'printdata
      'sumdata
   
   Set mArray = New CgrdArray
   
   If Not Operate(ErrCode) Then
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

Public Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   mVSP.CancelPrintFile = mVSP.SaveFile And Not flaglastrec

   Call PrintFooter
      
   mVSP.CancelPrintFile = False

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

   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      ' ======= Default Report Head  ================
      Call Printnewpage
      Call PrintHeader
      
      .CancelPrintFile = False

   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub Printnewpage()
On Error GoTo ErrHandle
Dim strSortItem As String
Dim strDate As String
Dim pCol() As Long
   With mVSP
      .TableBorder = tbNone
      
      mOverlayY = .currentY
      
      If mParam("SERVICE_OPTION") = "2" Then
         strSortItem = "อายุการใช้งานไม่เกิน" & Space$(1) & mParam("ECO_LIFE_MOF") & " ปี"
      ElseIf mParam("SERVICE_OPTION") = "3" Then
         strSortItem = "อายุการใช้งานเกิน" & Space$(1) & mParam("ECO_LIFE_MOF") & " ปี"
      Else
         strSortItem = "ไม่ระบุอายุการใช้งาน"
      End If
       
      ' ROW 1
      
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      Call PrintHeaderGlobal(mVSP, TITLE_NAME, TITLE_NAME2 & Space$(1) & strSortItem & Space$(1) & TITLE_NAME3, "", , , "<10|^80|>10;", "<22|^56|>22;")

   
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Printnewpage")
   Err.Raise gErrhandler.LastErrNo, "Printnewpage", gErrhandler.LastErrMsg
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
         sTableHead = "เงื่อนไข : ศูนย์เครื่องจักรกล: " & Format_Org(OldOrg_ID) & Space$(2) & OldOrg_NAME
      End If
      
      Call mVSP.AddTable("<100|;", "", sTableHead & "|;", pCol())

      Call mVSP.AddTable("<100|;", "", mConditionName & "|;", pCol())
            
      mVSP.FontSize = 12
      
      dblLastY = mVSP.currentY
      
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 7)
      
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "ลำดับที่|หมายเลขรหัสกรม|เลขทะเบียน|วันจดทะเบียน|เครื่องจักร|เครื่องยนต์|ราคา;"
      Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol(), , , , , False)
      m_Y2 = mVSP.currentY
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 5, 6)
      m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos())
      sTableHead = "||||ยี่ห้อ|เลขตัวรถ|ยี่ห้อ|หมายเลขเครื่องยนต์ที่จดทะเบียน|;"
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol(), , , , , False)
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 7)
      For a = 1 To 7
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, a, mVSP.currentY, dblLastY)
      Next a
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, dblLastY)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 6, mVSP.currentY, m_Y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 8, mVSP.currentY, m_Y2)
      

   mVSP.TableBorder = tbAll
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim strSOption As String
Dim pSASD As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim selectedCount As Long
   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   strSOption = mParam("SERVICE_OPTION")     'อายุการใช้งาน
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", strSOption) Then GoTo BEFORE_EXIT
   If mParam("ECO_LIFE_MOF") <> "" Then      'อายุการใช้งานกรมบัญชีกลาง
      If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_MOF", mParam("ECO_LIFE_MOF")) Then GoTo BEFORE_EXIT
   End If
   If mParam("ORG_ID") <> "" Then            'รหัสอ้างอิงหน่วยงาน
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   End If
   
   selectedCount = 0
   mConditionName = ""
   Dim tmp As String
   For i = 1 To mArrayRegType.ItemCount
      If mArrayRegType(i, 0) <> "0" And mArrayRegType(i, 0) <> "False" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "REG_TYPE_ID", mArrayRegType(i, 3), selectedCount) Then GoTo BEFORE_EXIT
         selectedCount = selectedCount + 1
         tmp = mArrayRegType(i, 1) & " " & mArrayRegType(i, 2)
         If i <> 1 Then mConditionName = mConditionName & " , "
         mConditionName = mConditionName & tmp
      End If
   Next i
   
   
   
   If mConditionName <> "" Then
      mConditionName = "เงื่อนไขรหัสจดทะเบียน : " & mConditionName
   End If
   
   If mParam("SERVICE_OPTION") <> "" Then
      If mParam("SERVICE_OPTION") = "1" Then
         mConditionName = mConditionName & " , อายุการใช้งาน : ไม่ระบุ "
      ElseIf mParam("SERVICE_OPTION") = "1" Then
         mConditionName = mConditionName & " , อายุการใช้งาน : อายุไม่เกิน " & mParam("ECO_LIFE_MOF") & " ปี"
      ElseIf mParam("SERVICE_OPTION") = "1" Then
         mConditionName = mConditionName & " , อายุการใช้งาน : อายุเกิน " & mParam("ECO_LIFE_MOF") & " ปี"
      End If

   End If
         
         
         
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_COUNT", selectedCount) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_RepEMSR108", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If

   

   lngRowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   lngColCount = val(SASDGetValue(gSaSc, rcode, COL_COUNT))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   mArray.Clear
   sData = gSaSc.SASDGetValue(rcode, row_count)
   Rowcount = val(sData)
   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear
      
      For i = 0 To Rowcount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
'         pData(CONST_NO) = val(pData(CONST_NO)) + 1
         
         
         pData(CONST_ORG_CODE) = pDataReturn(CONST_ORG_CODE) '0)
         pData(CONST_ORG_NAME) = pDataReturn(CONST_ORG_NAME) '1)
         
         pData(CONST_DOH_NO) = Format_DohId(pDataReturn(CONST_DOH_NO)) '2
         pData(CONST_LICENSE_NUM) = pDataReturn(CONST_LICENSE_NUM) '3
         pData(CONST_LICENSE_DATE) = ThaiDate(pDataReturn(CONST_LICENSE_DATE), False) '4
         pData(CONST_EQ_MAKE_NAME) = pDataReturn(CONST_EQ_MAKE_NAME) '5
         pData(CONST_EQ_MODEL_NAME) = pDataReturn(CONST_EQ_MODEL_NAME) '6
         pData(CONST_CHASSIS_NUM) = pDataReturn(CONST_CHASSIS_NUM) '7
         pData(CONST_EN_MAKE_NAME) = pDataReturn(CONST_EN_MAKE_NAME) '8
         pData(CONST_EN_MODEL) = pDataReturn(CONST_EN_MODEL) '9
         pData(CONST_ENGINE_NUM) = pDataReturn(CONST_ENGINE_NUM) '10
         pData(CONST_COST) = Format(pDataReturn(CONST_COST), "#,##0.00") '11
         
         mArray.Add pData()
         
      Next i
      OldOrg_ID = mArray(1, CONST_ORG_CODE)
      OldOrg_NAME = mArray(1, CONST_ORG_NAME)
      
   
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



Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim Row_id As Long
   Operate = False
   
      If Not GetData(ErrCode) Then GoTo BEFORE_EXIT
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
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      flgsave_pr_Head = False
      For i = 1 To Rowcount
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = False
         Row_id = Row_id + 1
         If i = 1 Then
            
            strprint = Row_id & "|" & mArray(i, CONST_DOH_NO) & "|" & _
                       mArray(i, CONST_LICENSE_NUM) & "|" & mArray(i, CONST_LICENSE_DATE) & "|" & _
                       mArray(i, CONST_EQ_MAKE_NAME) & "|" & _
                       mArray(i, CONST_CHASSIS_NUM) & "|" & mArray(i, CONST_EN_MAKE_NAME) & "|" & _
                       mArray(i, CONST_ENGINE_NUM) & "|" & _
                       mArray(i, CONST_COST) & ";"


            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
            
            
         Else
            If OldOrg_ID <> mArray(i, CONST_ORG_CODE) Then
               OldOrg_ID = mArray(i, CONST_ORG_CODE)
               OldOrg_NAME = mArray(i, CONST_ORG_NAME)
               .NewPage
               Row_id = 1
            End If
         
         
         .TableBorder = tbAll
         strprint = Row_id & "|" & mArray(i, CONST_DOH_NO) & "|" & _
                     mArray(i, CONST_LICENSE_NUM) & "|" & mArray(i, CONST_LICENSE_DATE) & "|" & _
                     mArray(i, CONST_EQ_MAKE_NAME) & "|" & _
                     mArray(i, CONST_CHASSIS_NUM) & "|" & mArray(i, CONST_EN_MAKE_NAME) & "|" & _
                     mArray(i, CONST_ENGINE_NUM) & "|" & _
                     mArray(i, CONST_COST) & ";"

          Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
         flgsave_pr_Head = True
         OldOrg_ID = mArray(i, CONST_ORG_CODE)
         OldOrg_NAME = mArray(i, CONST_ORG_NAME)
         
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
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
End Sub
