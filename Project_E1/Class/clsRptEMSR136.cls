VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR136"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR136"
Private Const SCREEN_ID = "EMSR136"
Private TITLE_NAME As String

Private Const C_ORIENTATION = orPortrait
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
Private Const C_HEAD_FILE_FORMAT2 As String = "<25|^40|>35;"
Private Const COLUMN_FORMAT  As String = "^4|^12|^6|^9|^9|^10|^6|^10|^6|^8;"
Private Const DETAIL_FORMAT  As String = "^4|<12|^6|<9|<9|^10|>6|<10|^6|<8;"
Private Const COLUMN_ORG_ID  As String = "<4|96;"
Private Const CONST_COL_COUNT = 9
Private Const CONST_SEND_DOC_NO = 0
Private Const CONST_SEND_DOC_DATE = 1
Private Const CONST_SEND_FROM = 2
Private Const CONST_SEND_TO = 3
Private Const CONST_SEND_TYPE = 4
Private Const CONST_QUANTITY = 5
Private Const CONST_RESP_DOC_NO = 6
Private Const CONST_RESP_DOC_DATE = 7
Private Const CONST_REMARK = 8

Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mExcel As Object
Private mParam As New Collection

Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean

Private mArrayDetail As CgrdArray
Private mArray As CgrdArray
Private mArrayRegType As CgrdArray

Private m_PWidth As Long
Private m_LWidth As Long
Private Rowcount As Long

Private flaglastrec As Boolean

Private mskOrgid_from As String
Private txtOrgName_From As String
Private mskOrgid_To As String
Private txtOrgName_To As String

Private mOverlayY As Double
Private mDetailPart As Boolean
Private mOrgName As String
Private isNewGroup As Boolean
Private Enum COL_DETAIL
   EQ_DOH_NO_D = 0
   EQ_MAKE_NAME_D
   LICENSE_NUM_D
   INSUR_NO_D
   SEND_DOC_NO_D
   SEND_DOC_DATE_D
   SEND_FROM_D
   SEND_TO_D
   SEND_TYPE_D
   RESP_DOC_NO_D
   RESP_DOC_DATE_D
   REMARK_D
   ORG_CODE_D
   ORG_NAME_D
   COUNT_D
End Enum

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings
Dim strDate As String
Dim tmpStr As String
Dim pcol() As Long

   With mvsp

      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)

      ' ======= Default Report Head  ================
      mOverlayY = .currentY

      .TableBorder = tbNone

       'row 1
      .FontName = G_FONTNAMETOP
      
      
       If mParam("FROM_SEND_MONTH_NAME") <> "" And mParam("TO_SEND_MONTH_NAME") <> "" Then
          tmpStr = mParam("BUDGET_YEAR")
          If val(mParam("FROM_SEND_MONTH")) >= 10 Then
             tmpStr = val(mParam("BUDGET_YEAR")) - 1
          End If
          strDate = mParam("FROM_SEND_MONTH_NAME") & " " & tmpStr & " - " & mParam("TO_SEND_MONTH_NAME") & " " & mParam("BUDGET_YEAR")
       ElseIf mParam("FROM_SEND_MONTH_NAME") <> "" Then
          tmpStr = mParam("BUDGET_YEAR")
          If val(mParam("FROM_SEND_MONTH")) >= 10 Then
             tmpStr = val(mParam("BUDGET_YEAR")) - 1
          End If
          strDate = mParam("FROM_SEND_MONTH_NAME") & " " & mParam("BUDGET_YEAR")
       Else
          strDate = "ตุลาคม " & val(mParam("BUDGET_YEAR")) - 1 & " - กันยายน " & mParam("BUDGET_YEAR")
       End If
       
      
       TITLE_NAME = "ทะเบียนหนังสือส่ง - รับงานประกันภัย (" & strDate & ")"
             

      
      Call PrintHeaderGlobal(mvsp, TITLE_NAME, "", "")

      Call print_condition
      Call PrintHeader

      .CancelPrintFile = False

      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With
      
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHearderDetail()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings
Dim sFormats As String
Dim sTableHead As String
Dim pcol() As Long

   If Not mblnPrintHeader Then Exit Sub

   With mvsp
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = 10 'G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      .TableBorder = tbAll
      sTableHead = "ลำดับที่|หมายเลขรหัสกรม|ยี่ห้อ|เลขทะเบียน|เลขที่กรมธรรม์|เลขที่ส่ง|ลงวันที่|จาก|ถึง|เรื่อง|เลขที่ออก|วันที่|หมายเหตุ;"
      sFormats = "^4|^9|^9|^5|^8|^11|^6|^6|^6|^11|^11|^6|^8;"
      
      Call .AddExportCol("ศูนย์เครื่องจักรกล|")
      Call .AddTable(sFormats, "", sTableHead, pcol(), , , , , False)
      
      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
      
   End With
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHearderDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintHearderDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pcol() As Long
Dim dblLastY As Double
Dim y2 As Double
Dim i As Long


   If Not mblnPrintHeader Then Exit Sub

   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = 10
   mvsp.FontBold = G_FONTBOLDHEADER
   tblBorder = mvsp.TableBorder
   
   With mvsp
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder

      .FontName = G_FONTNAMEHEADER
      .FontSize = 12 'G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      dblLastY = .currentY
      
      If Not mDetailPart Then
         .TableBorder = tbNone
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 10)
   
         sFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
         sTableHead = "ลำดับที่|เลขที่ส่ง|ลงวันที่|จาก|ถึง|เรื่อง|จำนวน|เลขที่ออก|วันที่|หมายเหตุ;"
         Call .AddTable(sFormats(1), "", sTableHead, pcol(), , , , , False)
         y2 = .currentY
   
         sFormats(2) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
         sTableHead = "||||||กรมธรรม์|||;"
         Call .AddTable(sFormats(2), "", sTableHead, pcol(), , , , , False)
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 10)
         For i = 1 To 11
            Call DrawLineVerticalSpecial(mvsp, pcol(), COLUMN_FORMAT, i, .currentY, dblLastY)
         Next i
      ElseIf Not isNewGroup Then
         Call PrintHearderDetail
      End If
      
      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim strprint As String
   Dim pcol() As Long
   Dim Row_id As Long
   Dim strFormat As String
   Dim texHi As Double
   Dim tmpOrg As String
   Operate = False
   mDetailPart = False
   If Not GetData(errCode) Then GoTo BEFORE_EXIT
   With mvsp
      .Orientation = orLandscape
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT

      m_PWidth = .PageWidth
      m_LWidth = m_PWidth - .MarginLeft - .MarginRight

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 10 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL

      flaglastrec = False
      .StartDoc
      .TableBorder = tbAll
      For i = 1 To mArray.ItemCount
         Row_id = Row_id + 1

         .TableBorder = tbAll
         strprint = Format(i, "#,##0") & "|" & _
            mArray(i, CONST_SEND_DOC_NO) & "|" & _
            mArray(i, CONST_SEND_DOC_DATE) & "|" & _
            mArray(i, CONST_SEND_FROM) & "|" & _
            mArray(i, CONST_SEND_TO) & "|" & _
            mArray(i, CONST_SEND_TYPE) & "|" & _
            mArray(i, CONST_QUANTITY) & "|" & _
            mArray(i, CONST_RESP_DOC_NO) & "|" & _
            mArray(i, CONST_RESP_DOC_DATE) & "|" & _
            mArray(i, CONST_REMARK) & ";"
            
         Call .AddTable(DETAIL_FORMAT, "", strprint, pcol(), , , , , , True)

        ' .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
      Next i
      mDetailPart = True
      strFormat = "^4|^9|<9|^5|<8|<11|^6|<6|<6|^11|<11|^6|<8;"
      .FreeLine
      Row_id = 0
      For i = 1 To mArrayDetail.ItemCount
         
         If mOrgName <> mArrayDetail(i, COL_DETAIL.ORG_CODE_D) Then
            isNewGroup = True
            mOrgName = mArrayDetail(i, COL_DETAIL.ORG_CODE_D)
            strprint = mArrayDetail(i, COL_DETAIL.ORG_CODE_D) & " " & mArrayDetail(i, COL_DETAIL.ORG_NAME_D) & "|;"
            texHi = 0
            Call CalTable(mvsp, pcol, "<100|;", strprint, texHi)
            .TableBorder = tbNone
            
            Call ChkNewPage(texHi * 2)
            
            .ForceExportData = False
            Call .AddTable("<100|;", "", strprint, pcol(), , , , , , True)
            .ForceExportData = True
            
            .ForceExportData = IIf(i = 1, True, False)
            Call PrintHearderDetail
            .ForceExportData = True
            
            .TableBorder = tbAll
            Row_id = 0
         Else
            isNewGroup = False
         End If
         strprint = Format_Number(Row_id + 1, 0, False) & "|" & _
                     Format_DohId(mArrayDetail(i, COL_DETAIL.EQ_DOH_NO_D)) & "|" & _
                     mArrayDetail(i, COL_DETAIL.EQ_MAKE_NAME_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.LICENSE_NUM_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.INSUR_NO_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.SEND_DOC_NO_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.SEND_DOC_DATE_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.SEND_FROM_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.SEND_TO_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.SEND_TYPE_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.RESP_DOC_NO_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.RESP_DOC_DATE_D) & "|" & _
                     mArrayDetail(i, COL_DETAIL.REMARK_D) & ";"
         Call .AddExportCol("[" & Format_Org(mArrayDetail(i, COL_DETAIL.ORG_CODE_D)) & "] " & mArrayDetail(i, COL_DETAIL.ORG_NAME_D))
         Call .AddTable(strFormat, "", strprint, pcol(), , , , , , True)
         Row_id = Row_id + 1
      Next i
      flaglastrec = True
      .EndDoc

   End With

END_PAGE:
   Call modUtil.PrintOverlayPageNo(mvsp, , mOverlayY)

   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Function
Private Function ChkNewPage(texHi As Double)
On Error GoTo ErrHandle
   
   With mvsp
      If .currentY + texHi * 3 > .PageHeight - .MarginBottom - 200 Then
         Call .NewPage
      End If
   End With
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkNewPage")
   Err.Raise gErrhandler.LastErrNo, "ChkNewPage", gErrhandler.LastErrMsg
End Function
Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Dim strSOption As String
   Dim pSASD As Long
   Dim sData As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim pData() As String, pDataReturn() As String
   Dim rcode As Long
   Dim i As Long
   Dim cls As clsPipeData
   
   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If mParam("FROM_SEND_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_SEND_ORG_CODE", Replace$(mParam("FROM_SEND_ORG_CODE"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "FROM_SEND_ORG_CODE", "") Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_SEND_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_SEND_ORG_CODE", Replace$(mParam("TO_SEND_ORG_CODE"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_SEND_ORG_CODE", "") Then GoTo BEFORE_EXIT
   End If

   If mParam("FROM_REC_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_REC_ORG_CODE", Replace$(mParam("FROM_REC_ORG_CODE"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "FROM_REC_ORG_CODE", "") Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_REC_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_REC_ORG_CODE", Replace$(mParam("TO_REC_ORG_CODE"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_REC_ORG_CODE", "") Then GoTo BEFORE_EXIT
   End If



   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_SEND_MONTH", mParam("TO_SEND_MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_SEND_MONTH", mParam("FROM_SEND_MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSR136", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, errCode) Then
      If errCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If

   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROWS"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COLUMNS"))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String

   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   
   Set mArray = New CgrdArray
   Call mArray.init(CONST_COL_COUNT)
   Call mArray.Clear

   For i = 0 To Rowcount - 1
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)

      pData(CONST_SEND_DOC_NO) = pDataReturn(CONST_SEND_DOC_NO)
      pData(CONST_SEND_DOC_DATE) = ThaiDate(pDataReturn(CONST_SEND_DOC_DATE), False)
      pData(CONST_SEND_FROM) = pDataReturn(CONST_SEND_FROM)
      pData(CONST_SEND_TO) = pDataReturn(CONST_SEND_TO)
      pData(CONST_SEND_TYPE) = DecodeSendType(pDataReturn(CONST_SEND_TYPE))
      pData(CONST_QUANTITY) = pDataReturn(CONST_QUANTITY)
      pData(CONST_RESP_DOC_NO) = pDataReturn(CONST_RESP_DOC_NO)
      pData(CONST_RESP_DOC_DATE) = ThaiDate(pDataReturn(CONST_RESP_DOC_DATE), False)
      pData(CONST_REMARK) = pDataReturn(CONST_REMARK)
      
      mArray.Add pData()
   Next i

   Set mArrayDetail = New CgrdArray
   Call mArrayDetail.init(COL_DETAIL.COUNT_D)
   Call mArrayDetail.Clear

   sData = gSaSc.SASDGetValue(rcode, "ROWS_D")
   lngRowCount = val(sData)
   Set cls = New clsPipeData
   Call cls.init(gSaSc, RowPipe, lngRowCount, COL_DETAIL.COUNT_D, rcode)

   ReDim pData(0 To COL_DETAIL.COUNT_D - 1) As String
 
   For i = 0 To lngRowCount - 1
      Call cls.SetValue(i, "RECORD_D")
      pData(COL_DETAIL.EQ_DOH_NO_D) = cls.GetValue(i)
      pData(COL_DETAIL.EQ_MAKE_NAME_D) = cls.GetValue(i)
      pData(COL_DETAIL.LICENSE_NUM_D) = cls.GetValue(i)
      pData(COL_DETAIL.INSUR_NO_D) = cls.GetValue(i)
      pData(COL_DETAIL.SEND_DOC_NO_D) = cls.GetValue(i)
      pData(COL_DETAIL.SEND_DOC_DATE_D) = ThaiDate(cls.GetValue(i))
      pData(COL_DETAIL.SEND_FROM_D) = cls.GetValue(i)
      pData(COL_DETAIL.SEND_TO_D) = cls.GetValue(i)
      pData(COL_DETAIL.SEND_TYPE_D) = DecodeSendType(cls.GetValue(i))
      pData(COL_DETAIL.RESP_DOC_NO_D) = cls.GetValue(i)
      pData(COL_DETAIL.RESP_DOC_DATE_D) = ThaiDate(cls.GetValue(i))
      pData(COL_DETAIL.REMARK_D) = cls.GetValue(i)
      pData(COL_DETAIL.ORG_CODE_D) = Format_Org(cls.GetValue(i))
      pData(COL_DETAIL.ORG_NAME_D) = cls.GetValue(i)
      mArrayDetail.Add pData
   Next i
   
   mOrgName = ""
   
   GetData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function DecodeSendType(value As String)
On Error GoTo ErrHandle
   
   Select Case value
      Case "L"
         DecodeSendType = "ขอส่งกรมธรรม์ภาคบังคับ"
      Case "C"
         DecodeSendType = "ขอส่งกรมธรรม์ภาคสมัครใจ"
      Case "A"
         DecodeSendType = "ขอส่งกรมธรรม์ภาคบังคับและภาคสมัครใจ"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeSendType")
   Err.Raise gErrhandler.LastErrNo, "DecodeSendType", gErrhandler.LastErrMsg
End Function

Private Sub print_condition()
On Error GoTo ErrHandle
Dim strprintcon As String
Dim pcol() As Long
Dim strFormat As String

   strFormat = "<100|;"
   strprintcon = ""
   
   strprintcon = "เงื่อนไข : "
   If mParam("FROM_SEND_ORG_CODE") <> "" And mParam("TO_SEND_ORG_CODE") <> "" And mParam("TO_SEND_ORG_CODE") <> mParam("FROM_SEND_ORG_CODE") Then
      mskOrgid_from = mParam("FROM_SEND_ORG_CODE")
      txtOrgName_From = mParam("FROM_SEND_ORG_NAME")
      mskOrgid_To = mParam("TO_SEND_ORG_CODE")
      txtOrgName_To = mParam("TO_SEND_ORG_NAME")
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลผู้ส่ง " & mskOrgid_from & " " & txtOrgName_From
      strprintcon = strprintcon & " ถึง " & mskOrgid_To & " " & txtOrgName_To & " ,"

   ElseIf mParam("FROM_SEND_ORG_CODE") <> "" Then
      mskOrgid_from = mParam("FROM_SEND_ORG_CODE")
      txtOrgName_From = mParam("FROM_SEND_ORG_NAME")
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลผู้ส่ง " & mskOrgid_from & " " & txtOrgName_From & " ,"

   End If

   If mParam("FROM_REC_ORG_CODE") <> "" And mParam("TO_REC_ORG_CODE") <> "" Then
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลผู้รับ " & mParam("FROM_REC_ORG_CODE") & " " & mParam("FROM_REC_ORG_NAME")
      strprintcon = strprintcon & " ถึง " & mParam("TO_REC_ORG_CODE") & " " & mParam("TO_REC_ORG_NAME") & " ,"
   ElseIf mParam("FROM_REC_ORG_CODE") <> "" And mParam("TO_REC_ORG_CODE") <> "" Then
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลผู้รับ " & mParam("FROM_REC_ORG_CODE") & " " & mParam("FROM_REC_ORG_NAME") & " ,"
   End If

      
   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   mvsp.FontSize = 12
   
   If Not mDetailPart Then Call mvsp.AddTable(strFormat, "", strprintcon, pcol(), , , , , , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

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

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
    Set mArrayRegType = RHS
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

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

   Set mArray = New CgrdArray
   Set mArrayDetail = New CgrdArray

   If Not Operate(errCode) Then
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

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
'   Prints = Operate(False, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_EndPage()
On Error GoTo ErrHandle

   mvsp.CancelPrintFile = mvsp.SaveFile And Not flaglastrec

   Call PrintFooter

   mvsp.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim yy As Long
Dim XX As Long

   With mvsp
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder

      .FontName = G_FONTNAMEBOTTOM
      .FontSize = 12 'G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM

      yy = .currentY
      XX = .currentX
      .currentX = .MarginLeft
      .currentY = .PageHeight - .MarginBottom + 50
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy

      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub
