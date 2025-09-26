VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR529"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR529"
Private Const SCREEN_ID = "ACCR529"
Private Const TITLE_NAME = "งบทดลอง (แบบ บช 05)"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2 As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_HEAD As String
Private DETAIL_ADJ_FORMAT As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean

Dim strprint As String
Dim mCol() As Long

Dim mEndConDate As String
Dim mEndBefDate As String
Private isLastPage As Boolean

Private Enum COL
   C_DATA_GROUP
   C_ACC_CATEGORY_ID
   C_GFMIS_ACC_CODE
   C_ACC_CODE
   C_ACC_NAME
   C_BEF_DR_AMT
   C_BEF_CR_AMT
   C_CUR_DR_AMT
   C_CUR_CR_AMT
   C_AFT_DR_AMT
   C_AFT_CR_AMT
   C_COUNT
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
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
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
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

      mvsp.CancelPrintFile = mvsp.SaveFile And Not isLastPage
      Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim mCol() As Long
   Dim strFormat As String
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String
   
   With mvsp


      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP
      
      Select Case mParam("MONTH")
         Case 10, 11, 12
            strBudget = val(mParam("BUDGET_YEAR")) - 1
         Case 1, 2, 3, 4, 5, 6, 7, 8, 9
            strBudget = mParam("BUDGET_YEAR")
      End Select
      
      sHeader1 = "เงินทุนหมุนเวียนค่าเครื่องจักรกล กรมทางหลวง"
      sHeader2 = TITLE_NAME
      sHeader3 = "สิ้นสุด ณ วันที่ " & ThaiLongDate(mEndConDate)
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<25|^50|>25;", fmtHeader2:="<25|^50|>25;", fmtHeader3:="<25|^50|>25;")

      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      .FreeLine
      strprint = "เงื่อนไข: ปีงบประมาณ: " & mParam("BUDGET_YEAR")
      strprint = strprint & ", " & IIf(mParam("CLOSE_BG_FLAG") = "Y", "รวมยอดปิดบัญชีสิ้นปี", "ไม่รวมยอดปิดบัญชีสิ้นปี")
      strprint = strprint & ", เดือน: " & LongMonthTH(mParam("MONTH"))
      strprint = strprint & ", รูปแบบข้อมูล " & mParam("TYPE_NAME")
      
      If mParam("ORG_ID") <> "" Then
         strprint = strprint & ", รหัสหน่วยงาน " & mParam("ORG_CODE") & " [" & mParam("ORG_NAME") & "]"
      End If
      
      strprint = strprint & "|"

      Call .AddTable("100|;", "", strprint, mCol())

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

   Dim tbdTemp As TableBorderSettings
   Dim sTableHead As String
   Dim dblTmpY As Double

   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = True
   
      tbdTemp = .TableBorder
      .TableBorder = tbColumns
      
      dblTmpY = .currentY
      Call DrawLineHorizonSpecial(mvsp, mCol, COLUMN_FORMAT, 1, 7)
      strprint = "|รหัสบัญชี|เลขบัญชี|ชื่อบัญชี" & _
                        "|ยอดยกมา (" & ThaiShortDateShortYear(mEndBefDate) & ")" & _
                        "|การเปลี่ยนแปลงระหว่างเดือน" & _
                        "|ยอดยกไป (" & ThaiShortDateShortYear(mEndConDate) & ")"
      Call .AddTable_MAdj(COLUMN_FORMAT, strprint, mCol, "")
      Call DrawLineHorizonSpecial(mvsp, mCol, COLUMN_FORMAT2, 5, 10)
      strprint = "|แยกประเภท|||เดบิต|เครดิต|เดบิต|เครดิต|เดบิต|เครดิต"
      Call .AddTable_MAdj(COLUMN_FORMAT2, strprint, mCol, "")
      Call DrawLineHorizonSpecial(mvsp, mCol, COLUMN_FORMAT2, 1, 10)
      
      .TableBorder = tbdTemp
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim Rowcount As Long
   Dim pdata(0 To COL.C_COUNT) As String
   Dim i As Long
   Dim strprint As String
   Dim mCol() As Long
   Dim cls As clsPipeData
   Dim strMoney() As String

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_BG_FLAG", mParam("CLOSE_BG_FLAG")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CON_TYPE", mParam("CON_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_MONTH", mParam("MONTH")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_RepACCR529", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(gSaSc.SASDGetValue(rcode, row_count))
   
   mEndConDate = SASDGetValue(gSaSc, rcode, "END_CON_DATE")
   mEndBefDate = SASDGetValue(gSaSc, rcode, "END_BEF_DATE")
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(COL.C_DATA_GROUP, "DATA_GROUP")
   Call cls.SetValue(COL.C_ACC_CATEGORY_ID, "ACC_CATEGORY_ID")
   Call cls.SetValue(COL.C_GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_BEF_DR_AMT, "BEF_DR_AMT")
   Call cls.SetValue(COL.C_BEF_CR_AMT, "BEF_CR_AMT")
   Call cls.SetValue(COL.C_CUR_DR_AMT, "CUR_DR_AMT")
   Call cls.SetValue(COL.C_CUR_CR_AMT, "CUR_CR_AMT")
   Call cls.SetValue(COL.C_AFT_DR_AMT, "AFT_DR_AMT")
   Call cls.SetValue(COL.C_AFT_CR_AMT, "AFT_CR_AMT")

   Call mArray.Init(COL.C_COUNT)
   For i = 0 To Rowcount - 1
      pdata(COL.C_DATA_GROUP) = cls.GetValue(COL.C_DATA_GROUP)
      pdata(COL.C_ACC_CATEGORY_ID) = cls.GetValue(COL.C_ACC_CATEGORY_ID)
      pdata(COL.C_GFMIS_ACC_CODE) = cls.GetValue(COL.C_GFMIS_ACC_CODE)
      pdata(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pdata(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pdata(COL.C_BEF_DR_AMT) = Format_Money(cls.GetValue(COL.C_BEF_DR_AMT))
      pdata(COL.C_BEF_CR_AMT) = Format_Money(cls.GetValue(COL.C_BEF_CR_AMT))
      pdata(COL.C_CUR_DR_AMT) = Format_Money(cls.GetValue(COL.C_CUR_DR_AMT))
      pdata(COL.C_CUR_CR_AMT) = Format_Money(cls.GetValue(COL.C_CUR_CR_AMT))
      pdata(COL.C_AFT_DR_AMT) = Format_Money(cls.GetValue(COL.C_AFT_DR_AMT))
      pdata(COL.C_AFT_CR_AMT) = Format_Money(cls.GetValue(COL.C_AFT_CR_AMT))
      
      mArray.Add pdata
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

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
      
   Dim sTmpAccCatID As String
   Dim dTmpY As Double
   Dim i As Long
      
   Operate = False
   
   With mvsp
      COLUMN_FORMAT = "^!0|^8|^6|^20|^22|^22|^!22;"
      COLUMN_FORMAT2 = "^!0|^8|^6|^20|^11|^11|^11|^11|^11|^!11;"
      DETAIL_FORMAT = "^!0|^8|^6|<20|>11|>11|>11|>11|>11|>!11;"
      DETAIL_FORMAT_HEAD = "^!0|^8|^6|^20|>11|>11|>11|>11|>11|>!11;"
      DETAIL_ADJ_FORMAT = "0|0|0.9|0|0|0|0|0|0|0"
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errcode)

'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
      
      sTmpAccCatID = ""
      For i = 1 To mArray.ItemCount
         
         If sTmpAccCatID <> mArray(i, COL.C_ACC_CATEGORY_ID) And Len(mArray(i, COL.C_ACC_CATEGORY_ID)) > 0 Then
            .FontBold = True
            .StartTable
            strprint = "|||" & GetAccCategoryDesc(mArray(i, COL.C_ACC_CATEGORY_ID)) & "||||||"
            Call .AddTable(DETAIL_FORMAT_HEAD, "", strprint, mCol)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 10)
            .EndTable
            
            sTmpAccCatID = mArray(i, COL.C_ACC_CATEGORY_ID)
         End If
         
         .FontBold = False
         If mArray(i, COL.C_DATA_GROUP) = "1" Then
            .FontBold = True
         ElseIf mArray(i, COL.C_DATA_GROUP) = "3" Then
            .FontBold = True
            .StartTable
         End If
         
         strprint = "|" & mArray(i, COL.C_GFMIS_ACC_CODE) _
                           & "|" & mArray(i, COL.C_ACC_CODE) _
                           & "|" & mArray(i, COL.C_ACC_NAME) _
                           & "|" & mArray(i, COL.C_BEF_DR_AMT) _
                           & "|" & mArray(i, COL.C_BEF_CR_AMT) _
                           & "|" & mArray(i, COL.C_CUR_DR_AMT) _
                           & "|" & mArray(i, COL.C_CUR_CR_AMT) _
                           & "|" & mArray(i, COL.C_AFT_DR_AMT) _
                           & "|" & mArray(i, COL.C_AFT_CR_AMT)
         
'         Call .AddTable(DETAIL_FORMAT, "", strPrint, mCol, , , , , False)
'         Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, mCol, DETAIL_ADJ_FORMAT)
         
         If mArray(i, COL.C_DATA_GROUP) = "3" Then
            Call .AddTable_MAdj("^!0|^8|^6|>20|>11|>11|>11|>11|>11|>!11;", strprint, mCol, DETAIL_ADJ_FORMAT)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 10)
            .EndTable
            dTmpY = .currentY
            .currentY = .currentY + 30
            Call DrawLineHorizonSpecial(mvsp, mCol, "^!0|^8|^6|>20|>11|>11|>11|>11|>11|>!11;", 5, 10)
            .currentY = dTmpY
         
         Else
            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, mCol, DETAIL_ADJ_FORMAT)
         End If
      Next i

        isLastPage = True
        
      .EndDoc

      Call PrintOverlayPageNo(mvsp)
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Function GetAccCategoryDesc(id As String) As String
On Error GoTo ErrHandle
   
   Dim sDesc As String
   
   Select Case id
      Case "1": sDesc = "สินทรัพย์"
      Case "2": sDesc = "หนี้สิน"
      Case "3": sDesc = "ทุน"
      Case "4": sDesc = "รายได้"
      Case "5": sDesc = "ค่าใช้จ่าย"
   End Select
   
   GetAccCategoryDesc = sDesc
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
