VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF852"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "ClsRptEMSF852"


Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private mOverleyY As Long


Private Const CONST_FORMAT_TABLE_HEAD = "  ^6|^16|^17|^12|^12|^13|^12|^12" & VSP_NEW_LINE '8 cols
Private Const CONST_FORMAT_TABLE_DETAIL = "^6|<16|<17|^12|>12|>13|>12|<!12" & VSP_NEW_LINE '8 cols
Private Const CONST_FORMAT_TABLE_HEAD2 = "  ^7|^26|^26|^13|^28" & VSP_NEW_LINE '5 cols
Private Const CONST_FORMAT_TABLE_DETAIL2 = "^!0|^7|<26|<26|^13|<!28" & VSP_NEW_LINE '5 cols
Private Const CONST_FORMAT_TABLE_HEAD3 = "  ^6|^24|^23|^11|^11|^25" & VSP_NEW_LINE '6 cols
Private Const CONST_FORMAT_TABLE_DETAIL3 = "^!0|^6|<24|<23|^11|>11|<!25" & VSP_NEW_LINE '6 cols
Private Const CONST_FORMAT_HEADER_REPORT = "<22|^48|>30" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<22|^56|>22" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 10
Private Const CONST_EQ_TYPE_NAME = 0 ' ชื่อประเภทเครื่องจักรกล(ช่องรายการ)
Private Const CONST_EQ_MAKE_MODEL = 1 ' ยี่ห้อ / รุ่น
Private Const CONST_COST = 2 '  ราคาซื้อหรือได้มา
Private Const CONST_ESTIMATE_VALUE = 3 ' ราคาประเมินตามสภาพที่เป็นจริง
Private Const CONST_DOH_NO = 4 '  หมายเลขเครื่องจักรกล
Private Const CONST_DOC_DATE = 5 'วันที่เอกสาร
Private Const CONST_DOC_NO = 6 'เลขที่ประกาศ
Private Const CONST_PRICE_MIN = 7 'ราคาประเมินขั้นต่ำ
Private Const CONST_REMARK = 8 'หมายเหตุ
Private Const CONST_ANN_ERN_AMT = 9 'จำนวนเงินวางหลักประกัน


Private Const CONST_FIX_Y_BOTTOM_LINE = 11906.4 '12302.4  'font 12
'Private Const CONST_FIX_Y_COMMITTEE = 4060 '3664 '(font 14)   3564(font 12)
Private Const CONST_FIX_Y_COMMITTEE = 4144.8 '(font 14 + 1FreeLine)

Private newButtomPosition As Double

Private mAnnType As String
Private mDetailRemark As String

Private mDoDetailRemark As Boolean
Private mDetailRemarkY As Double

Private mCommitteeMin1 As String
Private mCommitteeMin2 As String
Private mCommitteeMin3 As String
Private mPositionMin1 As String
Private mPositionMin2 As String
Private mPositionMin3 As String
 
Private mDocNo As String
Private mDocDate As String


Private mLastYofHeader As Double
Private mblOverFixPosition As Boolean
Private mblPrintCommittee As Boolean
Private mCommHei As Double




Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mPara.count
        mPara.Remove 1
    Next i
    Set mPara = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

  Call ClearParam
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle

   Call mPara.Add(Item, Key)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_clsReport_CGridArrayIndex")
   Err.Raise gErrhandler.LastErrNo, "PropLet_clsReport_CGridArrayIndex", gErrhandler.LastErrMsg
End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
Dim i As Long
   For i = 1 To mPara.count
      mPara.Remove (i)
   Next
   Set mPara = Nothing
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   clsReport_Previews = preview_report(ErrCode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle

   Set mVSP = RHS

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim i As Long

'''   newButtomPosition = ((314.4 * 27) + mLastYofHeader)
   newButtomPosition = mVSP.PageHeight - (mVSP.MarginBottom + mCommHei + 400)
   
   If mPara("REPORT_CODE") = "EMSF852" Then
      If mblPrintCommittee = True Then  'manual newpage

         For i = 1 To 9
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, i, mLastYofHeader, newButtomPosition)
         Next i
         mVSP.DrawLine mVSP.MarginLeft, newButtomPosition, mVSP.PageWidth - mVSP.MarginRight, newButtomPosition

      Else 'auto newpage
         For i = 1 To 9
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, i, mLastYofHeader, mVSP.PageHeight - mVSP.MarginBottom)
         Next i
         mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom
         Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, 1, 8)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   Call PrintHeaderReport
   Call PrintHeaderTable

   mDoDetailRemark = True
   mDetailRemarkY = mVSP.currentY
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub



Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim rData() As String
Dim i As Long
Dim k As Long
Dim data_pipe As String

Dim in_BUDGET_EQUIP_TYPE As String
Dim in_Org_ID As String
Dim in_DOC_NO As String
Dim in_SERVICE_OPTION As String
Dim in_DISPOSAL_METHOD_ID As String


Dim out_EQ_TYPE_NAME As String
Dim out_eq_make_model As String
Dim out_COST As String
Dim out_ESTIMATE_VALUE As String
Dim out_DOH_NO As String
Dim out_DOC_DATE As String
Dim out_DOC_NO As String
Dim out_PRICE_MIN As String
Dim out_REMARK As String
Dim out_ANN_ERN_AMT As String


Dim lng_EQ_TYPE_NAME As Long
Dim lng_eq_make_model As Long
Dim lng_COST As Long
Dim lng_ESTIMATE_VALUE As Long
Dim lng_DOH_NO As Long
Dim lng_doc_date As Long
Dim lng_DOC_NO As Long

Dim ServiceName As String
Dim blnEOF As Boolean
Dim strprint As String

Dim dblFirstY As Double

Dim bIsDetailRemark As Boolean
Dim bFinDetailRemark As Boolean
Dim iTmpIdx As Integer
Dim dCalHeight As Double


   preview_report = False

   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_Org_ID = Trim$(mPara("ORG_ID"))
   in_DOC_NO = Trim$(mPara("DOC_NO"))
   in_SERVICE_OPTION = Trim$(mPara("SERVICE_OPTION"))
   in_DISPOSAL_METHOD_ID = Trim$(mPara("DISPOSAL_METHOD_ID"))
   
   
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   
   

   
   'ServiceName = "E8_GetEQDisposal"
   ServiceName = "E8_GetEQBefDisposal"
   If Not CallService(gSaSc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   

   mDocDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   mDocNo = SASDGetValue(gSaSc, rcode, "DOC_NO")
  
  mAnnType = SASDGetValue(gSaSc, rcode, "ANN_TYPE")
  mDetailRemark = SASDGetValue(gSaSc, rcode, "DETAIL_REMARK")
  
   mCommitteeMin1 = Trim$(SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN1"))
   mCommitteeMin2 = Trim$(SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN2"))
   mCommitteeMin3 = Trim$(SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN3"))
   mPositionMin1 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION_MIN1"))
   mPositionMin2 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION_MIN2"))
   mPositionMin3 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION_MIN3"))

   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String

   lng_COST = 1
   lng_doc_date = 1
   lng_DOC_NO = 1
   lng_DOH_NO = 1
   lng_eq_make_model = 1
   lng_EQ_TYPE_NAME = 1
   lng_ESTIMATE_VALUE = 1
   
   
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL

   If mPara("REPORT_CODE") = "EMSF852" Then
      mVSP.TableBorder = tbNone
   Else
      mVSP.TableBorder = tbAll
   End If

   For i = 1 To lngRowCount
   
      out_EQ_TYPE_NAME = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_NAME", i - 1)
      out_eq_make_model = SASDGetValue_Array(gSaSc, rcode, "EQ_MAKE_MODEL", i - 1)
      out_COST = SASDGetValue_Array(gSaSc, rcode, "COST", i - 1)
      If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
         out_ESTIMATE_VALUE = SASDGetValue_Array(gSaSc, rcode, "ESTIMATE_VALUE", i - 1)
      Else
         out_ESTIMATE_VALUE = SASDGetValue_Array(gSaSc, rcode, "PRESENT_VALUE", i - 1)
      End If
      out_DOH_NO = SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i - 1)
      out_PRICE_MIN = SASDGetValue_Array(gSaSc, rcode, "PRICE_MIN", i - 1)
      out_REMARK = SASDGetValue_Array(gSaSc, rcode, "REMARK", i - 1)
      out_ANN_ERN_AMT = SASDGetValue_Array(gSaSc, rcode, "ANN_ERN_AMT", i - 1)
      
      'Format data
      pData(CONST_EQ_MAKE_MODEL) = out_eq_make_model
      pData(CONST_EQ_TYPE_NAME) = out_EQ_TYPE_NAME
      If Len(out_DOH_NO) > 0 Then
         pData(CONST_DOH_NO) = Format_Machine(out_DOH_NO)
      End If
      pData(CONST_COST) = Format_Number(out_COST)
      pData(CONST_ESTIMATE_VALUE) = Format_Number(out_ESTIMATE_VALUE)
      pData(CONST_PRICE_MIN) = Format_Number(out_PRICE_MIN)
      If Len(Trim(mDetailRemark)) = 0 Then
         pData(CONST_REMARK) = out_REMARK
      End If
      pData(CONST_ANN_ERN_AMT) = Format_Number(out_ANN_ERN_AMT)
      
      
      
      
      If mPara("REPORT_CODE") = "EMSF852" Then
         If i = 1 And Len(Trim(mDetailRemark)) <> 0 And mDoDetailRemark And Not bFinDetailRemark Then
            mDoDetailRemark = False
            bIsDetailRemark = True
            dblFirstY = mVSP.currentY
            strprint = "|||||||" & mDetailRemark
            
            Call CalText_MAdj(mVSP, CONST_FORMAT_TABLE_DETAIL, strprint, 8, "0|0|0|0|0|0|0|0.9", rData, True)
            If UBound(rData) = 0 Then
               strprint = "|||||||" & rData(0)
               Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL)
               bFinDetailRemark = True
            Else
               For k = iTmpIdx To UBound(rData)
                  strprint = "|||||||" & rData(k)
                  
                  dCalHeight = 0
                  Call CalTable(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, strprint, dCalHeight)
                  If mVSP.currentY + dCalHeight > mVSP.PageHeightBeforeNewPage Then
                     iTmpIdx = k
                     Exit For
                  End If
                  Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL)
               Next k
               If k >= UBound(rData) Then
                  bFinDetailRemark = True
               End If
            End If
            
            mDetailRemarkY = mVSP.currentY
            mVSP.currentY = dblFirstY
         End If
         
         strprint = i & "|" & pData(CONST_EQ_TYPE_NAME) & "|" & pData(CONST_EQ_MAKE_MODEL) & "|" & pData(CONST_DOH_NO) & "|" & pData(CONST_COST) & "|" & pData(CONST_ESTIMATE_VALUE) & "|" & pData(CONST_PRICE_MIN) & "|" & pData(CONST_REMARK) & VSP_NEW_LINE
         
         If i = lngRowCount Then
            mCommHei = CalCommittee
            Call CalTable(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, strprint, mCommHei, "0|0.9|0.9|0|0|0|0|0.9")
            If mVSP.currentY + mCommHei > mVSP.PageHeightBeforeNewPage Then
               mVSP.NewPage
            End If
         End If
         
         Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL, "0|0.9|0.9|0|0|0|0|0.9")
      Else
         If i = 1 And Len(Trim(mDetailRemark)) <> 0 Then
            dblFirstY = mVSP.currentY
            strprint = "||||" & IIf(mAnnType = "D", "|", "") & "|" & mDetailRemark
            If mAnnType = "D" Then
               Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL3, "0|0|0|0|0|0|0.95")
            Else
               Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL2, "0|0|0|0|0|0.95")
            End If
            
            mDetailRemarkY = mVSP.currentY
            mVSP.currentY = dblFirstY
         End If
         
         strprint = "|" & i & "|" & pData(CONST_EQ_TYPE_NAME) & "|" & pData(CONST_EQ_MAKE_MODEL) & "|" & pData(CONST_DOH_NO) _
                        & IIf(mAnnType = "D", "|" & pData(CONST_ANN_ERN_AMT), "") _
                        & "|" & pData(CONST_REMARK) & VSP_NEW_LINE
         Call PrintDetail(strprint, IIf(mAnnType = "D", CONST_FORMAT_TABLE_DETAIL3, CONST_FORMAT_TABLE_DETAIL2))
         If i <> lngRowCount Then
            If mAnnType = "D" Then
               Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL3, 1, 6)
            Else
               Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL2, 1, 5)
            End If
         End If
      End If
      

      
   Next i
   
   If mPara("REPORT_CODE") = "EMSF852" Then
      If Len(Trim(mDetailRemark)) <> 0 And Not bFinDetailRemark Then
         If Not mDoDetailRemark Then
            mVSP.NewPage
         Else
            mVSP.currentY = mDetailRemarkY
         End If
         
         strprint = "|||||||" & mDetailRemark
         Call CalText_MAdj(mVSP, CONST_FORMAT_TABLE_DETAIL, strprint, 8, "0|0|0|0|0|0|0|0.9", rData, True)
         
         For k = iTmpIdx To UBound(rData) - 1
            strprint = "|||||||" & rData(k)
            dCalHeight = 0
            Call CalTable(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, strprint, dCalHeight)
            If mVSP.currentY + dCalHeight > mVSP.PageHeightBeforeNewPage Then
               mVSP.NewPage
            End If
            Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL)
         Next k
         bFinDetailRemark = True
      End If
      
      mCommHei = CalCommittee
      
      PrintCommittee
   Else
      If mVSP.currentY < mDetailRemarkY Then
         mVSP.currentY = mDetailRemarkY
      End If
      If mAnnType = "D" Then
         Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL3, 1, 7)
      Else
         Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL2, 1, 6)
      End If
   End If
   
   
   mVSP.EndDoc
   Call PrintOverlayPageNo(mVSP, , mOverleyY)
   mblPrintCommittee = False
   
   preview_report = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Function DateYMD2LongThaiDate(pDateYYYYMMDD As String) As String
On Error GoTo ErrHandle
Dim strTEMP() As String
Dim strDate As String

   strTEMP() = Split(ThaiLongDate(mDocDate), Space$(1))
   If UBound(strTEMP()) > 0 Then
      strDate = "วันที่ " & strTEMP(0) & " เดือน " & strTEMP(1) & " พ.ศ. " & strTEMP(2)
   End If
   
   DateYMD2LongThaiDate = strDate
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DateYMD2LongThaiDate")
   Err.Raise gErrhandler.LastErrNo, "DateYMD2LongThaiDate", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sCaption5 As String
Dim sHeader As String

   If mPara("REPORT_CODE") = "EMSF852" Then
      sCaption1 = "|บัญชีประเมินราคาขั้นต่ำ|" & VSP_NEW_LINE
      sCaption2 = "|เครื่องจักรกลและยานพาหนะ|วันที่พิมพ์ :" & Space$(2) & left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
      sCaption3 = "|ตามประกาศขายทอดตลาดที่" & Space$(2) & mDocNo & "|" & VSP_NEW_LINE
      If mDocDate <> "" Then
         sCaption4 = "|ลง" & DateYMD2LongThaiDate(mDocDate) & "|" & VSP_NEW_LINE
      Else
         sCaption4 = "||" & VSP_NEW_LINE
      End If
   Else
      sCaption1 = "|บัญชีแนบท้ายประกาศขายทอดตลาดที่" & Space$(2) & mDocNo & "|" & VSP_NEW_LINE
      If mDocDate <> "" Then
         sCaption2 = "|ลง" & DateYMD2LongThaiDate(mDocDate) & "|วันที่พิมพ์ :" & Space$(2) & left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
      Else
         sCaption2 = "||วันที่พิมพ์ :" & Space$(2) & left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
      End If
   End If
   

With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone

      If mPara("REPORT_CODE") = "EMSF852" Then
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable

      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption2, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable


         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption3, mCol, , , , , , True)
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption4, mCol, , , , , , True)
      Else
         .StartTable
            Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption1, mCol, , , , , False, True)
            Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
            Call .TableCell(12, tcFontSize, 1, 3)
            Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable

         .StartTable
            Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption2, mCol, , , , , False, True)
            Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
            Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
            Call .TableCell(12, tcFontSize, 1, 1)
            Call .TableCell(12, tcFontSize, 1, 3)
            Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
            Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable
      End If
     
         
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder

End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub





Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim sHeader As String
Dim lngstartY As Long
Dim lngLineSpacing As Long

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   lngLineSpacing = .LineSpacing
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbColumns
   


   If mPara("REPORT_CODE") = "EMSF852" Then
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
      sCaption = "ลำดับ|รายการ|ยี่ห้อ / รุ่น|หมายเลข|ราคาซื้อ|ราคาประเมิน|ราคาประเมิน|หมายเหตุ" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption, mCol, , , , , , True)
      sCaption = "ที่|||เครื่องจักรกล|หรือได้มา|ตามสภาพที่เป็นจริง" & vbCrLf & "ที่ได้รับอนุมัติ|ขั้นต่ำ|" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption, mCol, , , , , , True)
   Else
      .FreeLine
      lngstartY = .currentY
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
      sCaption = "ลำดับที่|รายการ|ยี่ห้อ / รุ่น|หมายเลข" & IIf(mAnnType = "D", "|จำนวนเงิน", "") & "|หมายเหตุ" & VSP_NEW_LINE
      Call .AddTable(IIf(mAnnType = "D", CONST_FORMAT_TABLE_HEAD3, CONST_FORMAT_TABLE_HEAD2), " ", sCaption, mCol, , , , , , True)
      sCaption = "|||เครื่องจักรกล" & IIf(mAnnType = "D", "|วางหลักประกัน", "") & "|" & VSP_NEW_LINE
      Call .AddTable(IIf(mAnnType = "D", CONST_FORMAT_TABLE_HEAD3, CONST_FORMAT_TABLE_HEAD2), " ", sCaption, mCol, , , , , , True)
      If mAnnType = "D" Then
         sCaption = "||||(บาท)|" & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_TABLE_HEAD3, " ", sCaption, mCol, , , , , , True)
      End If
   End If
   
   

   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   .LineSpacing = lngLineSpacing
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

   mLastYofHeader = .currentY
   
End With



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

   With mVSP
      .PaperSize = pprA4
      .Orientation = orPortrait
   
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT

      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   Err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal pStrPrint As String, ByVal pStrFormat As String, Optional ByVal pAdjFormat As String = "", Optional ByVal pIsDetailRemark As Boolean = False)
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim bDetailRemark As Boolean


bDetailRemark = Len(Trim(mDetailRemark)) <> 0

   With mVSP
   
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   If bDetailRemark Then
      .TableBorder = tbColumns
   End If
   
   If pAdjFormat = "" Then
      Call .AddTable(pStrFormat, "", pStrPrint, mCol, , , , , False, True)
   Else
      Call .AddTable_MAdj(pStrFormat, pStrPrint, mCol, pAdjFormat)
   End If

'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
      
   End With
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCommittee()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

Dim strPrint1 As String
Dim strPrint2 As String
Dim strPrint3 As String
Dim strPrint4 As String
Dim strPrint5 As String
Dim strPrint6 As String
Dim strPrint7 As String
Dim strPrint8 As String
Dim strPrint9 As String

Dim strFormat1 As String
Dim strFormat2 As String
Dim strFormat3 As String
Dim strFormat4 As String


   With mVSP
 
   If .currentY + mCommHei > .PageHeight - .MarginBottom Then
      .NewPage
   End If
   
   mblPrintCommittee = True
   
   .currentY = .PageHeight - .MarginBottom - mCommHei - 314.4 'ลบ 1 บรรทัด
   
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 14 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
      
   
   strFormat1 = ">38|^30      |<32" & VSP_NEW_LINE
   strPrint1 = "|คณะกรรมการประเมินราคาขั้นต่ำ|" & VSP_NEW_LINE
   
   strFormat2 = ">38|^30      |<32" & VSP_NEW_LINE
   strPrint2 = "ลงชื่อ|" & String$(48, ".") & "|ประธานกรรมการประเมินราคาขั้นต่ำ" & VSP_NEW_LINE
   strPrint3 = "ลงชื่อ|" & String$(48, ".") & "|กรรมการ" & VSP_NEW_LINE
   
   strFormat3 = ">36|<1|^30|<1|<32" & VSP_NEW_LINE
   strPrint4 = IIf(mCommitteeMin1 = "", "|(|" & mCommitteeMin1 & "|)|" & VSP_NEW_LINE, "||( " & mCommitteeMin1 & " )||" & VSP_NEW_LINE)
   strPrint5 = IIf(mCommitteeMin2 = "", "|(|" & mCommitteeMin2 & "|)|" & VSP_NEW_LINE, "||( " & mCommitteeMin2 & " )||" & VSP_NEW_LINE)
   strPrint6 = IIf(mCommitteeMin3 = "", "|(|" & mCommitteeMin3 & "|)|" & VSP_NEW_LINE, "||( " & mCommitteeMin3 & " )||" & VSP_NEW_LINE)
   
   strFormat4 = ">38|^30|32" & VSP_NEW_LINE
   strPrint7 = "ตำแหน่ง|" & mPositionMin1 & "|" & VSP_NEW_LINE
   strPrint8 = "ตำแหน่ง|" & mPositionMin2 & "|" & VSP_NEW_LINE
   strPrint9 = "ตำแหน่ง|" & mPositionMin3 & "|" & VSP_NEW_LINE
   
Dim bFontBold As Boolean

   bFontBold = .FontBold
   .FontBold = True
   Call .AddTable(strFormat1, " ", strPrint1, mCol, , , , , , True)
   .FreeLine
   
   .FontBold = bFontBold
   Call .AddTable(strFormat2, " ", strPrint2, mCol, , , , , , True)
   Call .AddTable(strFormat3, " ", strPrint4, mCol, , , , , , True)
   Call .AddTable(strFormat4, " ", strPrint7, mCol, , , , , , True)
   
'   .FreeLine
   
   Call .AddTable(strFormat2, " ", strPrint3, mCol, , , , , , True)
   Call .AddTable(strFormat3, " ", strPrint5, mCol, , , , , , True)
   Call .AddTable(strFormat4, " ", strPrint8, mCol, , , , , , True)

'   .FreeLine

   Call .AddTable(strFormat2, " ", strPrint3, mCol, , , , , , True)
   Call .AddTable(strFormat3, " ", strPrint6, mCol, , , , , , True)
   Call .AddTable(strFormat4, " ", strPrint9, mCol, , , , , , True)

      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************

   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommittee")
   Err.Raise gErrhandler.LastErrNo, "PrintCommittee", gErrhandler.LastErrMsg
End Sub

Private Function CalCommittee() As Double
On Error GoTo ErrHandle

   Dim colHei As Double
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim bFontBold As Boolean

   Dim strPrint1 As String
   Dim strPrint2 As String
   Dim strPrint3 As String
   Dim strPrint4 As String
   Dim strPrint5 As String
   Dim strPrint6 As String
   Dim strPrint7 As String
   Dim strPrint8 As String
   Dim strPrint9 As String
   
   Dim strFormat1 As String
   Dim strFormat2 As String
   Dim strFormat3 As String
   Dim strFormat4 As String

   colHei = 0
   With mVSP
   '*******************เก็บค่า*************************
      blnFBold = .FontBold
      lngFSize = .FontSize
      tblBorder = .TableBorder
   '***************************************************
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14
      .FontBold = G_FONTBOLDDETAIL
      
      strFormat1 = ">38|^30      |<32" & VSP_NEW_LINE
      strPrint1 = "|คณะกรรมการประเมินราคาขั้นต่ำ|" & VSP_NEW_LINE
      
      strFormat2 = ">38|^30      |<32" & VSP_NEW_LINE
      strPrint2 = "ลงชื่อ|" & String$(48, ".") & "|ประธานกรรมการประเมินราคาขั้นต่ำ" & VSP_NEW_LINE
      strPrint3 = "ลงชื่อ|" & String$(48, ".") & "|กรรมการ" & VSP_NEW_LINE
      
      strFormat3 = ">36|<1|^30|<1|<32" & VSP_NEW_LINE
      strPrint4 = IIf(mCommitteeMin1 = "", "|(|" & mCommitteeMin1 & "|)|" & VSP_NEW_LINE, "||( " & mCommitteeMin1 & " )||" & VSP_NEW_LINE)
      strPrint5 = IIf(mCommitteeMin2 = "", "|(|" & mCommitteeMin2 & "|)|" & VSP_NEW_LINE, "||( " & mCommitteeMin2 & " )||" & VSP_NEW_LINE)
      strPrint6 = IIf(mCommitteeMin3 = "", "|(|" & mCommitteeMin3 & "|)|" & VSP_NEW_LINE, "||( " & mCommitteeMin3 & " )||" & VSP_NEW_LINE)
      
      strFormat4 = ">38|^30|32" & VSP_NEW_LINE
      strPrint7 = "ตำแหน่ง|" & mPositionMin1 & "|" & VSP_NEW_LINE
      strPrint8 = "ตำแหน่ง|" & mPositionMin2 & "|" & VSP_NEW_LINE
      strPrint9 = "ตำแหน่ง|" & mPositionMin3 & "|" & VSP_NEW_LINE
   
      bFontBold = .FontBold
      .FontBold = True
      
      Call CalTable(mVSP, mCol, strFormat1, strPrint1, colHei)
      
      Call CalTable(mVSP, mCol, "<100|" & VSP_NEW_LINE, "|", colHei)
      
      .FontBold = bFontBold
      Call CalTable(mVSP, mCol, strFormat2, strPrint2, colHei)
      Call CalTable(mVSP, mCol, strFormat3, strPrint4, colHei)
      Call CalTable(mVSP, mCol, strFormat4, strPrint7, colHei)
      
      Call CalTable(mVSP, mCol, strFormat2, strPrint3, colHei)
      Call CalTable(mVSP, mCol, strFormat3, strPrint5, colHei)
      Call CalTable(mVSP, mCol, strFormat4, strPrint8, colHei)
   
      Call CalTable(mVSP, mCol, strFormat2, strPrint3, colHei)
      Call CalTable(mVSP, mCol, strFormat3, strPrint6, colHei)
      Call CalTable(mVSP, mCol, strFormat4, strPrint9, colHei)
         
   '*******************คืนค่า**************************
      .FontBold = blnFBold
      .FontSize = lngFSize
      .TableBorder = tblBorder
   '***************************************************
      
   End With

   CalCommittee = colHei
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalCommittee")
   Err.Raise gErrhandler.LastErrNo, "CalCommittee", gErrhandler.LastErrMsg
End Function
