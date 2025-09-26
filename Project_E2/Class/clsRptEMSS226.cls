VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS226"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS226"
Private Const SCREEN_ID = "EMSS226"
Private Const TITLE_NAME = "สืบค้นสัญญาเช่าที่อยู่ระหว่างผูกพันสัญญา"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT   As String
Private DETAIL_FORMAT   As String

Private Const CONST_COL_COUNT = 10
Private Const CONST_RENTER_TYPE = 1
Private Const CONST_RENTER_CODE = 2
Private Const CONST_RENTER_NAME = 3
Private Const CONST_RENTER_TAX_ID = 4
Private Const CONST_RENTER_ADDR = 5
Private Const CONST_RENTER_PRV = 6
Private Const CONST_RENTER_POSTCODE = 7
Private Const CONST_RENTER_TEL = 8
Private Const CONST_RENTER_FAX = 9

Private mcgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private flaglastrec As Boolean


Private mRenterType As String
Private mRenterCode As String
Private mRenterTaxID As String
Private mRenterName As String
Private mStatus As String
Private mOverleyY As Double
Private Enum COL
   SEQ
   DOC_NO
   CON_EFF_DATE
   CON_END_DATE
   ALL_CNT
   NET_RENT_AMT
   INV_CNT
   INV_AMT
   NOT_CNT
   NOT_AMT
   
   DOC_DATE
   RENT_ID
   count
End Enum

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
   Set mcgrdArray = RHS
   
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

   'Set mcgrdArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   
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


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
     
      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call printfooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
      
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
   Dim strPrint As String
   With mVSP
   
'      TextAlign = .TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      
      ' ======= Default Report Head  ================
      mOverleyY = .currentY
      .TableBorder = tbNone

      Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME, gCurrBudgetEquipDesc, strDate, , True)
      Call print_condition
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
  
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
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

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim pCurY As Long
Dim lngstartY As Long

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mVSP.TableBorder
   lngstartY = mVSP.currentY
   
   mVSP.TableBorder = tbNone
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   pCurY = mVSP.currentY
   
   mVSP.TableBorder = tbColumns
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER
   mVSP.FontBold = G_SRH_FONTBOLDHEADER
   
   sTableHead = "ลำดับที่|เลขที่สัญญาเช่า|วันที่เช่า|ถึงวันที่|จำนวนงวดทั้งหมด|จำนวนค่าเช่า (บาท)|จำนวนงวด|ค่าเช่าที่เรียกเก็บแล้ว|จำนวนงวด|ค่าเช่าที่ยัง;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , , , True)
   sTableHead = "||||||ที่เรียกเก็บแล้ว|(บาท)|ที่ยังไม่เรียกเก็บ|ไม่เรียกเก็บ (บาท);"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , , , True)
   
   mVSP.DrawLine mVSP.MarginLeft, pCurY, mVSP.MarginLeft, mVSP.currentY
   mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, pCurY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   mVSP.TableBorder = tbdTemp
   

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim tmpY As Double
Dim strPrint As String
Dim Row_Num As String
Dim pCol() As Long
Dim StartY As Long
Dim sumInv As Double
Dim sumNot As Double
Dim sumAll As Double
Dim frmSum As String

   Operate = False
   COLUMN_FORMAT = "^5|^20|^6|^6|^7|^8|^7|^8|^7|^8;"
   DETAIL_FORMAT = "^5|<20|^6|^6|^7|>8|^7|>8|^7|>8;"
   frmSum = ">44|>8|^7|>8|^7|>8;"
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      flaglastrec = False
      .StartDoc
      
      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL
      
      
       StartY = mVSP.currentY
       lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
      .TableBorder = tbAll
      sumInv = 0
      sumNot = 0
      sumAll = 0
      For i = 1 To mcgrdArray.ItemCount
 
         strPrint = CStr(i) & "|" & _
                    mcgrdArray(i, DOC_NO) & "|" & _
                    mcgrdArray(i, CON_EFF_DATE) & "|" & _
                    mcgrdArray(i, CON_END_DATE) & "|" & _
                    mcgrdArray(i, ALL_CNT) & "|" & _
                    mcgrdArray(i, NET_RENT_AMT) & "|" & _
                    mcgrdArray(i, INV_CNT) & "|" & _
                    mcgrdArray(i, INV_AMT) & "|" & _
                    mcgrdArray(i, NOT_CNT) & "|" & _
                    mcgrdArray(i, NOT_AMT) & "|;"

      
         sumInv = sumInv + CDbl(Format_Number(mcgrdArray(i, COL.INV_AMT), , False))
         sumNot = sumNot + CDbl(Format_Number(mcgrdArray(i, COL.NOT_AMT), , False))
         sumAll = sumAll + CDbl(Format_Number(mcgrdArray(i, COL.NET_RENT_AMT), , False))
         
         Call mVSP.AddTable(DETAIL_FORMAT, "", strPrint, pCol())
      Next i
      .TableBorder = tbNone
      tmpY = mVSP.currentY
      
      strPrint = "รวม|" & Format_Number(sumAll) & "||" & Format_Number(sumInv) & "||" & Format_Number(sumNot) & "|;"
      Call mVSP.AddTable(frmSum, "", strPrint, pCol())
      Call DrawLineHorizonSpecial(mVSP, pCol(), frmSum, 2, 6)
      Call DrawLineVerticalSpecial(mVSP, pCol(), frmSum, 2, tmpY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, pCol(), frmSum, 3, tmpY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, pCol(), frmSum, 4, tmpY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, pCol(), frmSum, 5, tmpY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, pCol(), frmSum, 6, tmpY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, pCol(), frmSum, 7, tmpY, mVSP.currentY)
      flaglastrec = True

      .EndDoc
      Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)
      .TableBorder = tbNone
      
      
   End With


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
Dim strPrint  As String
Dim mfontsize As Long
   
   mfontsize = mVSP.FontSize
   mVSP.FontName = G_SRH_FONTNAMEBOTTOM
   mVSP.FontSize = G_SRH_FONTSIZEBOTTOM
   mVSP.FontBold = G_SRH_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
'   mVSP.currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.FontSize = mfontsize
   mVSP.currentX = XX
   mVSP.currentY = yy
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub print_condition()
On Error GoTo ErrHandle

   Dim pCol() As Long
   Dim sTmp As String
   Dim sPrintcon As String
   Dim sFormat As String
   Dim sBudgetYear As String
   Dim sOrgFullCodeFr As String
   Dim sOrgFullCodeTo As String
   Dim sOrgNameFr As String
   Dim sOrgNameTo As String
   
   sTmp = ""
   sFormat = "<100|;"
   sPrintcon = "เงื่อนไข : "
   
   sBudgetYear = Trim$(frmEMSS226.txtBudgetYear.Text)
   If sBudgetYear <> "" Then
      sTmp = sTmp & frmEMSS226.lblBudgetYear.Caption & " " & sBudgetYear
   End If
   
   sOrgFullCodeFr = Trim$(frmEMSS226.mskOrg_code(0).Text)
   sOrgNameFr = Trim$(frmEMSS226.txtOrg_name(0).Text)
   sOrgFullCodeTo = Trim$(frmEMSS226.mskOrg_code(1).Text)
   sOrgNameTo = Trim$(frmEMSS226.txtOrg_name(1).Text)
   If sOrgNameFr <> "" Then
      If sTmp <> "" Then
         sTmp = sTmp & ", "
      End If
      If sOrgFullCodeFr = sOrgFullCodeTo Then
         sTmp = sTmp & frmEMSS226.lblorg(0).Caption & " " & sOrgFullCodeFr & " : " & sOrgNameFr
      Else
         sTmp = sTmp & "ตั้งแต่ " & frmEMSS226.lblorg(0).Caption & " " & sOrgFullCodeFr & " : " & sOrgNameFr & " ถึง " & sOrgFullCodeTo & " : " & sOrgNameTo
      End If
   End If
   
   If sTmp <> "" Then
      sPrintcon = sPrintcon & sTmp & "|"
      Call mVSP.AddTable(sFormat, "", sPrintcon, pCol())
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

