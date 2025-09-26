VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS619"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSS619"
Private Const SCREEN_ID = "EMSS619"
Private Const TITLE_NAME = "สืบค้นราคาอะไหล่ / พัสดุ"
Private Const TITLE_NAME2 = "งานเงินทุนหมุนเวียน"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25" & VSP_NEW_LINE
                                       '  1   2   3   4   5  6   7  8  9  10 11 12
Private Const COLUMN_FORMAT  As String = "^5|^13|^10|^13|^7|^5|^5|^10|^12|^7|^8|^5|" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^5|<13|<10|<13|^7|<5|^5|<10|<12|^7|>8|>5|" & VSP_NEW_LINE
        
Private Const CONST_COL_COUNT = 19
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2       'Enable
Private Const CONST_PART_ID = 3
Private Const CONST_PART_CODE = 4      'Enable
Private Const CONST_PART_NAME = 5      'Enable
Private Const CONST_PART_TYPE_ID = 6
Private Const CONST_PART_TYPE_CODE = 7 'Enable
Private Const CONST_PART_TYPE_NAME = 8 'Enable
Private Const CONST_UNIT_ID = 9
Private Const CONST_UNIT_CODE = 10
Private Const CONST_UNIT_NAME = 11     'Enable
Private Const CONST_MAKE_ID = 12
Private Const CONST_MAKE_CODE = 13     'Enable
Private Const CONST_MAKE_NAME = 14
Private Const CONST_F128_NO = 15       'Enable
Private Const CONST_F128_DATE = 16     'Enable
Private Const CONST_PRICE = 17         'Enable
Private Const CONST_QUANTITY = 18      'Enable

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
Private mMakeCode As String
Private mMakeName As String
Private mPartCode As String
Private mPartName As String
Private mDateFrom As String
Private mDateTo As String
Private flagLastRec As Boolean
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double
Private lngStartTabX As Long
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

   
      For a = 1 To 12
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
Dim m_Y2 As Double
Dim a As Long
   If Not mblnPrintHeader Then Exit Sub
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   mvsp.FontName = G_SRH_FONTNAMEHEADER
   mvsp.FontSize = G_SRH_FONTSIZEHEADER
   mvsp.FontBold = G_SRH_FONTBOLDHEADER
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 12)
   m_Y2 = mvsp.currentY
   lngStartTabY = mvsp.currentY
   sTableHead = "ลำดับที่|ศูนย์เครื่องจักรกล|หมายเลขพัสดุ|ชื่อพัสดุ|รหัสประเภท|ชื่อย่อ|รหัสยี่ห้อ|ชื่อยี่ห้อ|เลขที่|วันที่ซื้อ|ราคาซื้อ|จำนวน" & VSP_NEW_LINE
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
   sTableHead = "||||พัสดุ|หน่วยนับ|||ใบสั่งซื้อ / จ้าง|ครั้งหลังสุด|ครั้งหลังสุด|" & VSP_NEW_LINE
   
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 12)
   
   'Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, m_Y2)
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

   Operate = False
   
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      flagLastRec = False
      .StartDoc
      
      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL
      
      
       startY = mvsp.currentY
       lngTextHeight = mvsp.currentY - startY   ' เก็บความสูงของ text
      .TableBorder = tbNone
      
      For i = 1 To mCgrdArray.ItemCount
         Row_Num = i
         strprint = Row_Num & "|" & _
                     mCgrdArray(i, CONST_ORG_NAME) & "|" & _
                     mCgrdArray(i, CONST_PART_CODE) & "|" & _
                     mCgrdArray(i, CONST_PART_NAME) & "|" & _
                     mCgrdArray(i, CONST_PART_TYPE_CODE) & "|" & _
                     mCgrdArray(i, CONST_UNIT_NAME) & "|" & _
                     mCgrdArray(i, CONST_MAKE_CODE) & "|" & _
                     mCgrdArray(i, CONST_MAKE_NAME) & "|" & _
                     mCgrdArray(i, CONST_F128_NO) & "|" & _
                     mCgrdArray(i, CONST_F128_DATE) & "|" & _
                     mCgrdArray(i, CONST_PRICE) & "|" & _
                     mCgrdArray(i, CONST_QUANTITY)
         
         Call mvsp.AddTable(DETAIL_FORMAT, "", strprint, pCol())
         Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 12)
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

   strformat = "<100|" & VSP_NEW_LINE
   strprintcon = "เงื่อนไข : "
   If frmEMSS619.mskOrgCode.Text <> gConstOrgFormat And frmEMSS619.mskOrgCodeTo.Text <> gConstOrgFormat Then
      mOrgCode = Trim$(frmEMSS619.mskOrgCode.Text)
      mOrgName = Trim$(frmEMSS619.txtOrgName.Text)
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกล จาก " & mOrgCode & ": " & mOrgName
      mOrgCode = Trim$(frmEMSS619.mskOrgCodeTo.Text)
      mOrgName = Trim$(frmEMSS619.txtOrgNameTo.Text)
      strprintcon = strprintcon & " ถึง " & mOrgCode & ": " & mOrgName & ","
   ElseIf frmEMSS619.mskOrgCode.Text <> gConstOrgFormat Then
      mOrgCode = Trim$(frmEMSS619.mskOrgCode.Text)
      mOrgName = Trim$(frmEMSS619.txtOrgName.Text)
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกล " & mOrgCode & ": " & mOrgName & ","
   End If
   
   If frmEMSS619.mskOrgCode.Text <> "" Then
      strprintcon = strprintcon & vbCrLf
   End If

   If Len(Trim$(frmEMSS619.txtMakeCode.Text)) > 0 Then
      mMakeCode = Trim$(frmEMSS619.txtMakeCode.Text)
      strprintcon = strprintcon & " รหัสยี่ห้อพัสดุ: " & mMakeCode & ","
   End If

   If Len(Trim$(frmEMSS619.txtMakeName.Text)) > 0 Then
      mMakeName = Trim$(frmEMSS619.txtMakeName.Text)
      strprintcon = strprintcon & " ชื่อยี่ห้อพัสดุ : " & mMakeName & ","
   End If

   If Len(Trim$(frmEMSS619.txtPartCode.Text)) > 0 Then
      mPartCode = Trim$(frmEMSS619.txtPartCode.Text)
      strprintcon = strprintcon & " รหัสพัสดุ : " & mPartCode & ","
   End If

   If Len(Trim$(frmEMSS619.txtPartName.Text)) > 0 Then
      mPartName = Trim$(frmEMSS619.txtPartName.Text)
      strprintcon = strprintcon & " ชื่อพัสดุ : " & mPartName & ","
   End If
      

   
   If (Trim$(frmEMSS619.mskF128DateFrom.Text) <> gConstMskDate) Then
      mDateFrom = Trim$(frmEMSS619.mskF128DateFrom.Text)
      If (Trim$(frmEMSS619.mskF128DateTo.Text) <> gConstMskDate) Then
         mDateTo = Trim$(frmEMSS619.mskF128DateTo.Text)
         strprintcon = strprintcon & " วันที่ " & mDateFrom & " ถึง " & mDateTo & ","
      Else
         strprintcon = strprintcon & " วันที่ " & mDateFrom & ","
      End If
   End If

   If Trim$(frmEMSS619.txtPTypeName.Text) <> "" Then
      strprintcon = strprintcon & " รหัสประเภทพัสดุ " & Trim$(frmEMSS619.txtPTypeCode.Text) & ": " & Trim$(frmEMSS619.txtPTypeName.Text) & ","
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










