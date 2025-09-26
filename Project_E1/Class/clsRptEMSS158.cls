VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS158"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSS158"
Private Const SCREEN_ID = "EMSS158"
Private Const TITLE_NAME = "สืบค้นการโอนย้ายสังกัดของเครื่องจักรกล"

Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
Private Const COLUMN_FORMAT  As String = "^4|^5|^10|^7|^6|^8|^8|^9|^8|^6|^10|^6;"
Private Const DETAIL_FORMAT  As String = "^4|^5|<10|^7|<6|<8|<8|<9|<8|^6|<10|<6;"

Private Const CONST_COL_COUNT = 11

Private Enum COL
   ORDER_NO = 0
   ORG_FULLCODE
   Org_Name
   DOH_NO
   License_Num
   CHASSIS_NUM
   ENGINE_CUR_NAM
   EQ_MAKE_NAME
   EQ_MODEL_NAME
   APPR_DATE
   NEW_ORG
   TRANS_DESC
End Enum

Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private BudgetYear As String
Private txtEngId_From As String
Private txtEngName_From As String
Private txtEngId_To As String
Private txtEngName_To As String
Private txtRentGroupCode_From As String
Private txtRentGroupName_From As String
Private txtRentGroupCode_To As String
Private txtRentGroupName_To As String
Private mskOrgid_from As String
Private txtOrgName_From As String
Private mskOrgid_To As String
Private txtOrgName_To As String
Private mskNum_id As String
Private StartDate As String
Private EndDate As String
Private EquipIndicator As String
Private EquipStatus As String
Dim flaglastrec As Boolean

Private mOverlayY As Double
Private strDate As String

Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

Dim stmp As String

   'stmp = "^5|^11|^7|^9|^9|^10|^9|^9|^6|^10;"
   stmp = COLUMN_FORMAT

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   mvsp.FontName = G_SRH_FONTNAMEHEADER
   mvsp.FontSize = G_SRH_FONTSIZEHEADER - 1
   mvsp.FontBold = G_SRH_FONTBOLDHEADER
   sTableHead = "ลำดับที่|รหัสศูนย์ฯ ต้นสังกัด|ศูนย์เครื่องจักรกล" & vbCrLf & "ต้นสังกัด|หมายเลข" & vbCrLf & "เครื่องจักรกล|หมายเลข" & vbCrLf & "ทะเบียนรถ|หมายเลขตัวรถ|หมายเลขเครื่องยนต์ที่อยู่ปัจจุบัน|ยี่ห้อเครื่องจักรกล|รุ่นเครื่องจักรกล|วันที่โอนย้าย|ศูนย์เครื่องจักรกล" & vbCrLf & "ที่รับโอน|สถานะ การโอนย้าย;"
   Call mvsp.AddTable(stmp, "", sTableHead, pcol())
   
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim Row_Num As String
Dim pcol() As Long
Dim StartY As Long
Dim sStatus As String
Dim sDetail As String

   'sDetail = "^5|<11|^7|<9|<9|<10|<9|<9|^6|<10;"
   sDetail = DETAIL_FORMAT

   Operate = False
   
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      flaglastrec = False
      .StartDoc
      
      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL - 1
      .FontBold = G_SRH_FONTBOLDDETAIL
      
      
       StartY = mvsp.currentY
       lngTextHeight = mvsp.currentY - StartY   ' เก็บความสูงของ text
      .TableBorder = tbAll
      
      For i = 1 To mCgrdArray.ItemCount
         Row_Num = i
      
             strprint = mCgrdArray(i, COL.ORDER_NO) & "|" & _
                    mCgrdArray(i, COL.ORG_FULLCODE) & "|" & _
                     mCgrdArray(i, COL.Org_Name) & "|" & _
                     mCgrdArray(i, COL.DOH_NO) & "|" & _
                     mCgrdArray(i, COL.License_Num) & "|" & _
                     mCgrdArray(i, COL.CHASSIS_NUM) & "|" & _
                     mCgrdArray(i, COL.ENGINE_CUR_NAM) & "|" & _
                     mCgrdArray(i, COL.EQ_MAKE_NAME) & "|" & _
                     mCgrdArray(i, COL.EQ_MODEL_NAME) & "|" & _
                     mCgrdArray(i, COL.APPR_DATE) & "|" & _
                      mCgrdArray(i, COL.NEW_ORG) & "|" & _
                      mCgrdArray(i, COL.TRANS_DESC)

'         Call mvsp.AddTable(sDetail, "", strprint, pcol())
         Call mvsp.AddTable_MAdj(sDetail, strprint, pcol(), "0|0|0|0|0.90|0.95|0.95|0.90|0.90|0.90|0.90|0")
   
      Next i
      flaglastrec = True

      .EndDoc
      .TableBorder = tbNone
   
   End With

   Call modUtil.PrintOverlayPageNo(mvsp, , mOverlayY)

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pcol() As Long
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
   mvsp.Text = "รหัสรายงาน " & SCREEN_ID
   mvsp.TextAlign = taCenterMiddle
   mvsp.Text = "กรมทางหลวง"
   mvsp.TextAlign = taRightMiddle
   mvsp.Text = "ผู้พิมพ์ " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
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
Dim pcol() As Long
Dim strFormat As String

   strFormat = "<100;"
   strprintcon = "เงื่อนไข : "
   
   If frmEMSS158.txtYear.Text <> "" Then
      BudgetYear = frmEMSS158.txtYear.Text
      strprintcon = strprintcon & " ปีงบประมาณ " & BudgetYear & ","
   End If
   
   If frmEMSS158.mskDate(0).Text <> gConstMskDate And frmEMSS158.mskDate(1).Text <> gConstMskDate And frmEMSS158.mskDate(0).Text <> frmEMSS158.mskDate(1).Text Then
      StartDate = frmEMSS158.mskDate(0).Text
      EndDate = frmEMSS158.mskDate(1).Text
      strprintcon = strprintcon & " วันที่ตรวจรับ " & StartDate
      strprintcon = strprintcon & " ถึง " & EndDate & ","
   ElseIf frmEMSS158.mskDate(0).Text <> gConstMskDate Then
      StartDate = frmEMSS158.mskDate(0).Text
      strprintcon = strprintcon & " วันที่ตรวจรับ " & StartDate & ","
   End If


   If frmEMSS158.txtEngId_From.Text <> "" And frmEMSS158.txtEngId_To.Text <> "" And frmEMSS158.txtEngId_From.Text <> frmEMSS158.txtEngId_To.Text Then
      txtEngId_From = frmEMSS158.txtEngId_From.Text
      txtEngName_From = frmEMSS158.txtEngName_From.Text
      txtEngId_To = frmEMSS158.txtEngId_To.Text
      txtEngName_To = frmEMSS158.txtEngName_To.Text
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " " & txtEngName_From
      strprintcon = strprintcon & " ถึง " & txtEngId_To & " " & txtEngName_To & ","
   ElseIf frmEMSS158.txtEngId_From.Text <> "" Then
      txtEngId_From = frmEMSS158.txtEngId_From.Text
      txtEngName_From = frmEMSS158.txtEngName_From.Text
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " " & txtEngName_From & ","
   End If
   
   If frmEMSS158.txtOrgName_From.Text <> "" And frmEMSS158.txtOrgName_To.Text <> "" And frmEMSS158.txtOrgName_From.Text <> frmEMSS158.txtOrgName_To.Text Then
      mskOrgid_from = frmEMSS158.mskOrgid_from.Text
      txtOrgName_From = frmEMSS158.txtOrgName_From.Text
      mskOrgid_To = frmEMSS158.mskOrgid_To.Text
      txtOrgName_To = frmEMSS158.txtOrgName_To.Text
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From
      strprintcon = strprintcon & " ถึง " & mskOrgid_To & " " & txtOrgName_To & ","
   ElseIf frmEMSS158.txtOrgName_From.Text <> "" Then
      mskOrgid_from = frmEMSS158.mskOrgid_from.Text
      txtOrgName_From = frmEMSS158.txtOrgName_From.Text
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From & ","
   End If
   
   
   If frmEMSS158.txtRecOrgName(0).Text <> "" And frmEMSS158.txtRecOrgName(1).Text <> "" And frmEMSS158.txtRecOrgName(0).Text <> frmEMSS158.txtRecOrgName(1).Text Then
      mskOrgid_from = frmEMSS158.mskRecOrgCode(0).Text
      txtOrgName_From = frmEMSS158.txtRecOrgName(0).Text
      mskOrgid_To = frmEMSS158.mskRecOrgCode(1).Text
      txtOrgName_To = frmEMSS158.txtRecOrgName(1).Text
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลที่รับโอน " & mskOrgid_from & " " & txtOrgName_From
      strprintcon = strprintcon & " ถึง " & mskOrgid_To & " " & txtOrgName_To & ","
   ElseIf frmEMSS158.txtRecOrgName(0).Text <> "" Then
      mskOrgid_from = frmEMSS158.mskRecOrgCode(0).Text
      txtOrgName_From = frmEMSS158.txtRecOrgName(0).Text
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลที่รับโอน " & mskOrgid_from & " " & txtOrgName_From & ","
   End If
   
   If frmEMSS158.mskNum_id <> gConstMachineFormat8 Then
      If frmEMSS158.mskNum_id <> gConstMachineFormat9 Then
         mskNum_id = frmEMSS158.mskNum_id.Text
         strprintcon = strprintcon & " หมายเลขเครื่องจักรกล " & mskNum_id & ","
      End If
   End If
   
   If frmEMSS158.cboTransStatus.Text <> "" Then
      strprintcon = strprintcon & " สถานะการโอนย้าย " & frmEMSS158.cboTransStatus.Text & ","
   End If

   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   
   Call mvsp.AddTable_MAdj(strFormat, strprintcon, pcol(), "0.95")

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
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mCgrdArray = Nothing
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

   'Set mcgrdArray = New CgrdArray
   If Not Operate(errCode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_EndPage()
On Error GoTo ErrHandle
     
      If mvsp.SaveFile Then
        If Not mvsp.CancelPrintFile Then mvsp.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mvsp.CancelPrintFile = False
      
      Call PrintFooter
      
      If mvsp.SaveFile Then
         If mvsp.CancelPrintFile Then mvsp.CancelPrintFile = False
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

Private Sub mvsp_NewPage()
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
   Dim pcol() As Long
   Dim strprint As String
   With mvsp
   
'      TextAlign = .TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      
      If Trim$(strDate) = Empty Then
         strDate = ModMain.GetServerUserDate(True)
      End If
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      Call modUtil.PrintHeaderGlobal(mvsp, TITLE_NAME, "", strDate, , True)
      
      .TableBorder = tbNone
      
      .TextAlign = taRightTop
      .FontName = G_SRH_FONTNAMEPAGEDATE
      .FontSize = G_SRH_FONTSIZEPAGEDATE
      .FontBold = False
      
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


