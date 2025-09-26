VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR510"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานแบบ EF17 (แบบสรุปการผ่านรายการไปบัญชีแยกประเภท)"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private SCREEN_ID As String
Private MODULE_NAME As String
Dim strprint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String
Dim Index As Long

Dim CurrentEF17_NO As String
Dim CurrentSeqName As String

Private Enum col
   C_ORG_NAME
   C_PASS_FROM
   C_SEQ_NO
   C_JOURNAL_NO
   C_DESCRIPTION
   C_ACC_NAME
   C_ACC_CODE
   C_DR_AMT
   C_CR_AMT
   C_ORDER_NO
   
   C_EF17_NO
   C_JOURNAL_DATE
   C_COUNT
End Enum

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

      Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 8)
'      Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
   Dim pcol() As Long
   Dim strFormat As String
   With mvsp


      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<25|^50|>!17|^!8;"
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!92|^!8|;", 2, 2)
      .StartTable
         Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "||แบบ EF17", pcol())
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 4)
      .EndTable
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!92|^!8|;", 2, 2)
      
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      
      .StartTable
        HEAD_FORMAT = "<25|^50|>25;"
        Call .AddTable(HEAD_FORMAT, "", "|แบบสรุปการผ่านรายการไปบัญชีแยกประเภท|", pcol())
        Call .AddTable_MAdj(HEAD_FORMAT, "||" & strDate & ";", pcol(), "0|0|1.6|;")
        
        Call .TableCell(False, tcFontBold, 2, 3)
        Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 2, 3)
        Call .TableCell(taRightTop, tcAlign, 2, 3)
      .EndTable
      

      Call .FreeLine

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
Dim pcol() As Long
Dim tbdTemp As TableBorderSettings

Dim sTableHead As String
Dim dblTmpY As Double

   If Not mblnPrintHeader Then Exit Sub


   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   
   If Index = 0 Then
      Index = 1
   End If
   
   HEAD_FORMAT = ">10|^25|>10|^15|>5|^12|>9|^14;"
   
   strprint = ""
   strprint = strprint & "หน่วยงาน|" & mParam("ORG_NAME") & "|"
   strprint = strprint & "ผ่านรายการจาก|" & mArray(Index, col.C_PASS_FROM) & "|"
   strprint = strprint & "งวดที่|" & mParam("SEQ_NAME") & "|"
   strprint = strprint & "เอกสารเลขที่|" & CurrentEF17_NO & ";"
              
   Call mvsp.AddTable_MAdj(HEAD_FORMAT, strprint, pcol, "")
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 2)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 4)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 6)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 8)
   
   mvsp.FreeLine
   
   mvsp.TableBorder = tbAll
   
   dblTmpY = mvsp.currentY
   strprint = "|วันที่|อ้างถึง|คำอธิบายผังบัญชี|เลขที่บัญชี|เดบิต||เครดิต|"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 9, dblTmpY, mvsp.currentY)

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
Dim RowCount As Long
Dim pData(0 To col.C_COUNT) As String
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO", mParam("SEQ_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   
   If mParam("PASS_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PASS_FROM", mParam("PASS_FROM")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("JOURNAL_NO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_NO", mParam("JOURNAL_NO")) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A5_RepACCR510", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, col.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(col.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(col.C_PASS_FROM, "EF_TYPE")
   Call cls.SetValue(col.C_SEQ_NO, "SEQ_NO")
   Call cls.SetValue(col.C_JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(col.C_DESCRIPTION, "JOURNAL_DESCRIPTION")
   Call cls.SetValue(col.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(col.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(col.C_DR_AMT, "DR_AMT")
   Call cls.SetValue(col.C_CR_AMT, "CR_AMT")
   Call cls.SetValue(col.C_ORDER_NO, "ORDER_NO")
   
   Call cls.SetValue(col.C_EF17_NO, "EF17_NO")
   Call cls.SetValue(col.C_JOURNAL_DATE, "JOURNAL_DATE")

   Call mArray.Init(col.C_COUNT)
   For i = 0 To RowCount - 1
      pData(col.C_ORG_NAME) = cls.GetValue(col.C_ORG_NAME)
      pData(col.C_PASS_FROM) = cls.GetValue(col.C_PASS_FROM)
      pData(col.C_SEQ_NO) = cls.GetValue(col.C_SEQ_NO)
      pData(col.C_JOURNAL_NO) = cls.GetValue(col.C_JOURNAL_NO)
      pData(col.C_DESCRIPTION) = cls.GetValue(col.C_DESCRIPTION)
      pData(col.C_ACC_NAME) = cls.GetValue(col.C_ACC_NAME)
      pData(col.C_ACC_CODE) = cls.GetValue(col.C_ACC_CODE)
      pData(col.C_DR_AMT) = Format_Money(cls.GetValue(col.C_DR_AMT))
      pData(col.C_CR_AMT) = Format_Money(cls.GetValue(col.C_CR_AMT))
      pData(col.C_ORDER_NO) = cls.GetValue(col.C_ORDER_NO)

      pData(col.C_EF17_NO) = cls.GetValue(col.C_EF17_NO)
      pData(col.C_JOURNAL_DATE) = cls.GetValue(col.C_JOURNAL_DATE)
      
      mArray.Add pData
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
   Dim dblTextHieght   As Double
   Dim strDetail       As String
   Dim strTmpEF        As String
   Dim strTmpNo        As String
   Dim strMoney()      As String
   Dim strTmpMoneyType As String

   Operate = False
   With mvsp
   
      HEAD_FORMAT = "<5|<5|^50|<10|^30;"
      
      COLUMN_FORMAT = " ^0|^7|^12|^40|^8|^15|^0|^15| ^0;"
      DETAIL_FORMAT = "^!0|^7|^12|<40|^8|>12|^3|>12|^!3;"
      
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errcode)

      '/////////////////////////////////StartDoc//////////////////////////////////////

      CurrentEF17_NO = mArray(1, col.C_EF17_NO)

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      For Index = 1 To mArray.ItemCount
         
         If strTmpEF <> mArray(Index, col.C_PASS_FROM) And strTmpEF <> "" Then
            .NewPage
         End If
            
         strTmpEF = mArray(Index, col.C_PASS_FROM)
            
         If strTmpNo <> mArray(Index, col.C_JOURNAL_NO) Then
            strDetail = "|" & ThaiDate(mArray(Index, col.C_JOURNAL_DATE), True)
            strDetail = strDetail & "|" & mArray(Index, col.C_JOURNAL_NO)
            strTmpNo = mArray(Index, col.C_JOURNAL_NO)
         Else
            strDetail = "||"
         End If
            
         If mArray(Index, col.C_ORDER_NO) = 0 Then
            strMoney = Split(mArray(Index, col.C_DR_AMT), ".")
               
            If strMoney(1) = "00" Then
               strMoney(1) = "-"
            End If
               
            If strTmpMoneyType = "DR" Then
               strDetail = strDetail & "|" & Space$(6)
            Else
               strDetail = strDetail & "|Dr. "
            End If
               
            strDetail = strDetail & mArray(Index, col.C_ACC_NAME) & "|" & mArray(Index, col.C_ACC_CODE) & "|" & strMoney(0) & "|" & strMoney(1) & "||"
               
            strTmpMoneyType = "DR"
         Else
            strMoney = Split(mArray(Index, col.C_CR_AMT), ".")
               
            If strMoney(1) = "00" Then
               strMoney(1) = "-"
            End If
               
            If strTmpMoneyType = "CR" Then
               strDetail = strDetail & "|" & Space$(18)
            Else
               strDetail = strDetail & "|" & Space$(12) & "Cr. "
            End If
               
            strDetail = strDetail & mArray(Index, col.C_ACC_NAME) & "|" & mArray(Index, col.C_ACC_CODE) & "|" & "||" & strMoney(0) & "|" & strMoney(1)
                                  
            strTmpMoneyType = "CR"
         End If
         
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
            
         If strTmpNo <> mArray(Index + 1, col.C_JOURNAL_NO) Then
            strDetail = "|||(" & mArray(Index, col.C_DESCRIPTION) & ")|||||"
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
            Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 9)
         End If
            
      Next Index
               
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp, , 1250)
      
   End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
