VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS617"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSS617"
Private Const SCREEN_ID = "EMSS617"
Private Const TITLE_NAME = "สืบค้นการจัดซื้อพัสดุเพื่อ Stock"
Private Const TITLE_NAME2 = "งานเงินทุนหมุนเวียน"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25" & VSP_NEW_LINE
'                                          1  2   3   4  5   6   7  8  9 10 11 12 13
Private Const COLUMN_FORMAT  As String = "^5|^13|^13|^10|^9|^10|^10|^9|^10|^9|^8|^9|^9|^7" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^5|<13|<13|<10|^9|<10|<10|^9|<10|^9|>8|^9|^9|<7" & VSP_NEW_LINE

Private Const EXPORT_COLUMN_FORMAT  As String = "^2|^4|^4|^3|^3|^4|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3" & VSP_NEW_LINE
Private Const EXPORT_DETAIL_FORMAT  As String = "^2|<4|<4|<3|^3|^4|<3|^3|<3|^3|>3|<3|^3|<3|^3|>3|^3|^3" & VSP_NEW_LINE
'
'Private Const COLUMN_FORMAT  As String = "^5|^17|^10|^6|^10|^6|^10|^6|^9|^6|^6|^6|^7|;"
'Private Const DETAIL_FORMAT  As String = "^5|<17|<10|^6|<10|^6|<10|^6|<9|^6|^6|^6|<7|;"
Private Const CONST_COL_COUNT = 25
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_BUY_ORG_ID = 3
Private Const CONST_BUY_ORG_CODE = 4
Private Const CONST_BUY_ORG_NAME = 5
Private Const CONST_F104_ID = 6
Private Const CONST_F104_NO = 7
Private Const CONST_F104_DATE = 8
Private Const CONST_F020_ID = 9
Private Const CONST_F020_NO = 10
Private Const CONST_F020_DATE = 11
Private Const CONST_F101_ID = 12
Private Const CONST_F101_NO = 13
Private Const CONST_F101_DATE = 14

Private Const CONST_F101_PRICE = 15
Private Const CONST_F122_NO = 16
Private Const CONST_F122_DATE = 17

Private Const CONST_F128_ID = 18
Private Const CONST_F128_NO = 19
Private Const CONST_F128_DATE = 20
Private Const CONST_F128_PRICE = 21
Private Const CONST_CONSIGNEE_DATE = 22
Private Const CONST_PAY_DATE = 23
Private Const CONST_STOCK_TYPE = 24

Private Const TOTAL_STATUS = "ทั้งหมด"

Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private mOrgCode As String
Private mOrgName As String
Private mF101Code As String
Private mF128Code As String
Private flagLastRec As Boolean
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double
Private lngStartTabY As Long

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
    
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
On Error GoTo ErrHandle
   Set mCgrdArray = RHS
   mCgrdArray.init (CONST_COL_COUNT)
   
   Exit Property
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_CGridArray")
    Err.Raise gErrhandler.LastErrNo, "clsReport_CGridArray", gErrhandler.LastErrMsg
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
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   'Set mcgrdArray = New CgrdArray
   If Not Operate(Errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
    
Dim a As Long
Dim pCol() As Long


      If flagLastRec = True Then mvsp.CancelPrintFile = False
      For a = 1 To 14
         Call DrawLineVerticalSpecial(mvsp, pCol(), COLUMN_FORMAT, a, mvsp.currentY, CDbl(lngStartTabY))
      Next a
      Call mvsp.DrawLine(mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, CDbl(lngStartTabY))

      If flagLastRec = True Then
         mvsp.CancelPrintFile = False
      Else
         mvsp.CancelPrintFile = True
      End If
      
      Call printfooter

      mvsp.CancelPrintFile = False
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strSortItem As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strprint As String
   With mvsp
   
'      TextAlign = .TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      Else
         lngStartCurrentX = mvsp.currentX
         lngStartCurrentY = mvsp.currentY
      End If
      
      mvsp.currentX = lngStartCurrentX
      mvsp.currentY = lngStartCurrentY
      
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
       ' ROW 1
      .FontName = G_SRH_FONTNAMETOP
      .FontSize = G_SRH_FONTSIZETOP
      .FontBold = G_SRH_FONTBOLDTOP
      .TextAlign = taCenterTop
      .Text = TITLE_NAME
      .FontName = G_SRH_FONTNAMEPAGEDATE
      .FontSize = G_SRH_FONTSIZEPAGEDATE
      .FontBold = G_SRH_FONTBOLDPAGEDATE
      .TextAlign = taRightTop
      .Text = "" & vbCrLf
'
'       ' ROW 2
      .FontName = G_SRH_FONTNAMETOP
      .FontSize = G_SRH_FONTSIZETOP
      .FontBold = G_SRH_FONTBOLDTOP
      .TextAlign = taCenterTop
'      .Text = TITLE_NAME2
      If gCurrBudgetType = "F" Then
         .Text = gBudgetType.NonGov_Desc
      ElseIf gCurrBudgetType = "B" Then
         .Text = gBudgetType.Gov_Desc
      End If
      .TextAlign = taRightTop
      .FontName = G_SRH_FONTNAMEPAGEDATE
      .FontSize = G_SRH_FONTSIZEPAGEDATE
      .FontBold = G_SRH_FONTBOLDPAGEDATE
      strDate = GetServerUserDate(True)
      .Text = "วันที่พิมพ์ : " & strDate & vbCrLf
            
      
      .FontBold = False
      
      Call print_condition
      
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      
      .CancelPrintFile = False

   End With
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim sExportTableHead As String
Dim m_Y2 As Double
Dim a As Long
Dim blnPrintData As Boolean
Dim blnExportData As Boolean

   If Not mblnPrintHeader Then Exit Sub
   
   tbdTemp = mvsp.TableBorder
   blnPrintData = mvsp.ForcePrintData
   blnExportData = mvsp.ForceExportData
   
   mvsp.TableBorder = tbNone
   mvsp.FontName = G_SRH_FONTNAMEHEADER
   mvsp.FontSize = G_SRH_FONTSIZEHEADER
   mvsp.FontBold = G_SRH_FONTBOLDHEADER
   
   mvsp.ForcePrintData = True
   mvsp.ForceExportData = False
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 14)
   m_Y2 = mvsp.currentY
   lngStartTabY = mvsp.currentY
   sTableHead = "ลำดับ" & vbCrLf & "ที่|ศูนย์เครื่องจักรกล|ศูนย์เครื่องจักรกล" & vbCrLf & "ผู้ซื้อ|เลขที่ใบเบิก|วันที่จัดทำ" & vbCrLf & "ใบเบิก|เลขที่" & vbCrLf & "พ.20|เลขที่" & vbCrLf & "พ.1-01|วันที่จัดทำ" & vbCrLf & "พ.1-01|เลขที่" & vbCrLf & "พ.1-28|วันที่จัดทำ" & vbCrLf & "พ.1-28|ราคา " & vbCrLf & " พ.1-28|วันที่ตรวจรับ|วันที่จ่าย|ประเภท" & vbCrLf & "การขอ" & VSP_NEW_LINE
'   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
' sTableHead = "ที่|||ใบเบิก|พ.20|พ.1-01|พ.1-01|พ.1-28|พ.1-28|พ.1-28|||การขอ;"
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
'   For a = 1 To 13
'      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, a, mVSP.currentY, m_Y2)
'   Next a
'   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, m_Y2)
'
   mvsp.ForcePrintData = False
   mvsp.ForceExportData = True
   sExportTableHead = "ลำดับที่|" & frmEMSS617.grdData.Columns(3).Caption & "|" & frmEMSS617.grdData.Columns(6).Caption & "|" _
   & frmEMSS617.grdData.Columns(8).Caption & "|" & frmEMSS617.grdData.Columns(9).Caption & "|" & frmEMSS617.grdData.Columns(11).Caption & "|" _
   & frmEMSS617.grdData.Columns(12).Caption & "|" & frmEMSS617.grdData.Columns(14).Caption & "|" & frmEMSS617.grdData.Columns(15).Caption & "|" _
   & frmEMSS617.grdData.Columns(16).Caption & "|" & frmEMSS617.grdData.Columns(17).Caption & "|" & frmEMSS617.grdData.Columns(18).Caption & "|" _
   & frmEMSS617.grdData.Columns(20).Caption & "|" & frmEMSS617.grdData.Columns(21).Caption & "|" & frmEMSS617.grdData.Columns(22).Caption & "|" _
   & frmEMSS617.grdData.Columns(23).Caption & "|" & frmEMSS617.grdData.Columns(24).Caption & "|" & frmEMSS617.grdData.Columns(25).Caption & VSP_NEW_LINE
   Call mvsp.AddTable(EXPORT_COLUMN_FORMAT, "", sExportTableHead, pCol())
   mvsp.ForcePrintData = blnPrintData
   mvsp.ForceExportData = blnExportData

   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim Row_Num As String
Dim pCol() As Long
Dim startY As Long
Dim blnPrintData As Boolean
Dim blnExportData As Boolean

   Operate = False
   
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      blnPrintData = .ForcePrintData
      blnExportData = .ForceExportData
      
      flagLastRec = False
      .StartDoc
      
      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL
      
      
       startY = mvsp.currentY
       lngTextHeight = mvsp.currentY - startY   ' เก็บความสูงของ text
      .TableBorder = tbAll
           
      For i = 1 To mCgrdArray.ItemCount
         Row_Num = i
         strprint = Row_Num & "|" & _
                     mCgrdArray(i, CONST_ORG_NAME) & "|" & _
                     mCgrdArray(i, CONST_BUY_ORG_NAME) & "|" & _
                     mCgrdArray(i, CONST_F104_NO) & "|" & _
                     mCgrdArray(i, CONST_F104_DATE) & "|" & _
                     mCgrdArray(i, CONST_F020_NO) & "|" & _
                     mCgrdArray(i, CONST_F101_NO) & "|" & _
                     mCgrdArray(i, CONST_F101_DATE) & "|" & _
                     mCgrdArray(i, CONST_F128_NO) & "|" & _
                     mCgrdArray(i, CONST_F128_DATE) & "|" & _
                     mCgrdArray(i, CONST_F128_PRICE) & "|" & _
                     mCgrdArray(i, CONST_CONSIGNEE_DATE) & "|" & _
                     mCgrdArray(i, CONST_PAY_DATE) & "|" & _
                     mCgrdArray(i, CONST_STOCK_TYPE) & VSP_NEW_LINE
                     
         .ForcePrintData = True
         .ForceExportData = False
         Call mvsp.AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "0|0.9|0.9|0.9|0|0.9|0.9|0|0.9|0|0|0|0|0")
         Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 14)
         
         strprint = Row_Num & "|" & _
                    mCgrdArray(i, CONST_ORG_NAME) & "|" & _
                    mCgrdArray(i, CONST_BUY_ORG_NAME) & "|" & _
                    mCgrdArray(i, CONST_F104_NO) & "|" & _
                    mCgrdArray(i, CONST_F104_DATE) & "|" & _
                    mCgrdArray(i, CONST_F020_NO) & "|" & _
                    mCgrdArray(i, CONST_F020_DATE) & "|" & _
                    mCgrdArray(i, CONST_F101_NO) & "|" & _
                    mCgrdArray(i, CONST_F101_DATE) & "|" & _
                    mCgrdArray(i, CONST_F101_PRICE) & "|" & _
                    mCgrdArray(i, CONST_F122_NO) & "|" & _
                    mCgrdArray(i, CONST_F122_DATE) & "|" & _
                    mCgrdArray(i, CONST_F128_NO) & "|" & _
                    mCgrdArray(i, CONST_F128_DATE) & "|" & _
                    mCgrdArray(i, CONST_F128_PRICE) & "|" & _
                    mCgrdArray(i, CONST_CONSIGNEE_DATE) & "|" & _
                    mCgrdArray(i, CONST_PAY_DATE) & "|" & _
                    mCgrdArray(i, CONST_STOCK_TYPE) & VSP_NEW_LINE
         .ForcePrintData = False
         .ForceExportData = True
         Call mvsp.AddTable_MAdj(EXPORT_DETAIL_FORMAT, strprint, pCol(), "0|0.9|0.9|0.9|0|0|0.9|0|0.9|0|0|0.9|0|0.9|0|0|0|0")
   
         .ForcePrintData = blnPrintData
         .ForceExportData = blnExportData
      Next i
      flagLastRec = True

      .EndDoc
      .TableBorder = tbNone
   
   End With

Call PrintOverlayPageNo(mvsp, , 0)
   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


Private Sub printfooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim mfontsize As Long
   
   mfontsize = mvsp.FontSize
   mvsp.FontName = G_SRH_FONTNAMEBOTTOM
   mvsp.FontSize = G_SRH_FONTSIZEBOTTOM
   mvsp.FontBold = G_SRH_FONTBOLDBOTTOM
   yy = mvsp.currentY
   XX = mvsp.currentX
   mvsp.currentX = mvsp.MarginLeft
   mvsp.currentY = mvsp.PageHeight - mvsp.MarginBottom + 50
'   mVSP.currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
   mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY
   mvsp.TextAlign = taLeftMiddle
   mvsp.Text = "รหัสรายงาน : " & SCREEN_ID
   mvsp.TextAlign = taCenterMiddle
   mvsp.Text = "กรมทางหลวง"
   mvsp.TextAlign = taRightMiddle
   mvsp.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mvsp.FontSize = mfontsize
   mvsp.currentX = XX
   mvsp.currentY = yy
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub print_condition()
On Error GoTo ErrHandle

Dim strprintcon As String
Dim pCol() As Long
Dim strformat As String

   strformat = "<150|<10" & VSP_NEW_LINE
   strprintcon = "เงื่อนไข : "
   
   If frmEMSS617.mskOrgCode.Text <> gConstOrgFormat And frmEMSS617.mskOrgCodeTo.Text <> gConstOrgFormat Then
      mOrgCode = Trim$(frmEMSS617.mskOrgCode.Text)
      mOrgName = Trim$(frmEMSS617.txtOrgName.Text)
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกล จาก " & mOrgCode & ": " & mOrgName
      mOrgCode = Trim$(frmEMSS617.mskOrgCodeTo.Text)
      mOrgName = Trim$(frmEMSS617.txtOrgNameTo.Text)
      strprintcon = strprintcon & " ถึง " & mOrgCode & ": " & mOrgName & ","
   ElseIf frmEMSS617.mskOrgCode.Text <> gConstOrgFormat Then
      mOrgCode = Trim$(frmEMSS617.mskOrgCode.Text)
      mOrgName = Trim$(frmEMSS617.txtOrgName.Text)
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกล " & mOrgCode & ": " & mOrgName & ","
   End If
   
   If Trim$(frmEMSS617.mskOrgCode.Text) <> gConstOrgFormat Then
      If frmEMSS617.mskBuyOrgCodeFrom.Text <> gConstOrgFormat Then
         strprintcon = strprintcon & " "
      Else
         strprintcon = strprintcon & vbCrLf
      End If
   End If
      
   If frmEMSS617.mskBuyOrgCodeFrom.Text <> gConstOrgFormat And frmEMSS617.mskBuyOrgCodeTo.Text <> gConstOrgFormat Then
      mOrgCode = Trim$(frmEMSS617.mskBuyOrgCodeFrom.Text)
      mOrgName = Trim$(frmEMSS617.txtBuyOrgNameFrom.Text)
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลผู้ซื้อ จาก " & mOrgCode & ": " & mOrgName
      mOrgCode = Trim$(frmEMSS617.mskBuyOrgCodeTo.Text)
      mOrgName = Trim$(frmEMSS617.txtBuyOrgNameTo.Text)
      strprintcon = strprintcon & " ถึง " & mOrgCode & ": " & mOrgName & ","
   ElseIf frmEMSS617.mskBuyOrgCodeFrom.Text <> gConstOrgFormat Then
      mOrgCode = Trim$(frmEMSS617.mskBuyOrgCodeFrom.Text)
      mOrgName = Trim$(frmEMSS617.txtBuyOrgNameFrom.Text)
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลผู้ซื้อ " & mOrgCode & ": " & mOrgName & ","
   End If
   
   If Trim$(frmEMSS617.mskBuyOrgCodeFrom.Text) <> gConstOrgFormat Then
      strprintcon = strprintcon & vbCrLf
   End If
   
   If Len(Trim$(frmEMSS617.txtF104_no.Text)) > 0 Then
      strprintcon = strprintcon & " เลขที่ใบเบิก : " & Trim$(frmEMSS617.txtF104_no.Text) & ","
   End If
   
   If Len(Trim$(frmEMSS617.txtf101_no.Text)) > 0 Then
      mF101Code = Trim$(frmEMSS617.txtf101_no.Text)
      strprintcon = strprintcon & " เลขที่ พ.1-01 : " & mF101Code & ","
   End If

   If Len(Trim$(frmEMSS617.txtF128_NO.Text)) > 0 Then
      mF128Code = Trim$(frmEMSS617.txtF128_NO.Text)
      strprintcon = strprintcon & " เลขที่ พ.1-28 : " & mF128Code & ","
   End If
   
   If Len(Trim$(frmEMSS617.txtF020.Text)) > 0 Then
      strprintcon = strprintcon & " เลขที่ พ.20 : " & Trim$(frmEMSS617.txtF020.Text) & ","
   End If

   If (frmEMSS617.mskDate(0).Text <> gConstMskDate) And (frmEMSS617.mskDate(1).Text <> gConstMskDate) Then
      strprintcon = strprintcon & " ตั้งแต่วันที่ : " & frmEMSS617.mskDate(0).Text & " ถึง " & frmEMSS617.mskDate(1).Text & ","
   ElseIf (frmEMSS617.mskDate(0).Text <> gConstMskDate) Then
      strprintcon = strprintcon & " วันที่ : " & frmEMSS617.mskDate(0).Text & ","
   End If

   If Trim$(frmEMSS617.cboOption.Text) <> TOTAL_STATUS Then
      strprintcon = strprintcon & " ประเภทการขอซื้อ/จ้าง : " & Trim$(frmEMSS617.cboOption.Text) & ","
   End If
   
   If Trim$(frmEMSS617.cboStatus.Text) <> TOTAL_STATUS Then
      strprintcon = strprintcon & " สถานะเอกสาร : " & Trim$(frmEMSS617.cboStatus.Text) & ","
   End If
   
   If Trim$(frmEMSS617.cboPayStatus.Text) <> TOTAL_STATUS Then
      strprintcon = strprintcon & " สถานะการจ่าย : " & Trim$(frmEMSS617.cboPayStatus.Text) & ","
   End If
   
   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   Call mvsp.AddTable(strformat, "", strprintcon, pCol())
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub






