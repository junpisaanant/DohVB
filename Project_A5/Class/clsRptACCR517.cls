VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR517"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Implements clsReport

Private Const TITLE_NAME As String = "รายงานกระดาษทำการรายเดือนสะสม"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2 As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT  As String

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
Private isLastPage As Boolean
Dim i As Long

Private Enum COL
   C_BE_YYYYMM
   C_YYYYMM
   C_ACC_CODE
   C_ORG_FULLCODE
   C_ORG_NAME
   C_ACC_NAME
   C_B_DR_AMT
   C_B_CR_AMT
   C_A_DR_AMT
   C_A_CR_AMT
   C_T_DR_AMT
   C_T_CR_AMT
   C_A_T_DR_AMT
   C_A_T_CR_AMT
   C_B_T_DR_AMT
   C_B_T_CR_AMT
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
   Dim pcol() As Long
   Dim strFormat As String
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String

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

      If i = 0 Then
         i = 1
      End If

      Select Case mParam("MONTH")
         Case 10, 11, 12
            strBudget = val(mParam("BUDGET_YEAR")) - 1
         Case 1, 2, 3, 4, 5, 6, 7, 8, 9
            strBudget = mParam("BUDGET_YEAR")
      End Select

       sHeader1 = "กระดาษทำการรายเดือนสะสม"
       sHeader2 = mArray(i, COL.C_ORG_FULLCODE) & " " & mArray(i, COL.C_ORG_NAME) & _
                          " ประจำเดือน " & LongMonthTH(mParam("MONTH")) & " " & strBudget
       sHeader3 = ""
       Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<25|^50|>25;", fmtHeader2:="<25|^50|>25;")
     

      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call .FreeLine
      
      strprint = "เงื่อนไข: รูปแบบการแสดงรายงาน " & mParam("TYPE_NAME")

      If mParam("CLOSE_BG_FLAG") = "Y" Then
        strprint = strprint & ", รวมยอดปิดบัญชีสิ้นปี"
      Else
        strprint = strprint & ", ไม่รวมยอดปิดบัญชีสิ้นปี"
      End If
      
      strprint = strprint & ", ปีงบประมาณ: " & mParam("BUDGET_YEAR")
      strprint = strprint & "|"

      Call .AddTable("100|;", "", strprint, pcol())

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


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings

Dim sTableHead As String
Dim dblTmpY As Double

   If Not mblnPrintHeader Then Exit Sub


   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   dblTmpY = mvsp.currentY
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 12)
      
   strprint = "รหัส|รายการ|ยอดยกมา||ยอดระหว่างเดือน||ยอดคงเหลือ " & _
                    Mid$(GetLastDateOfMonth(mParam("MONTH"), mParam("BUDGET_YEAR")), 9, 2) & " " & _
                    ShortMonthTH(mParam("MONTH")) & " " & Mid$(mParam("BUDGET_YEAR"), 3, 2) & "||งบกำไรขาดทุน||งบดุล||"
                    
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 3, 12)
   strprint = "บัญชี||Dr.|Cr.|Dr.|Cr.|Dr.|Cr.|Dr.|Cr.|Dr.|Cr."
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 12)
   
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpY, mvsp.currentY)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 12, dblTmpY, mvsp.currentY)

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
Dim pcol() As Long
Dim cls As clsPipeData
Dim strMoney() As String
Dim strOrgFullCode As String

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "CON_TYPE", mParam("CON_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH", mParam("MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_BG_FLAG", mParam("CLOSE_BG_FLAG")) Then GoTo BEFORE_EXIT

   If mParam("ORG_ID") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A5_RepACCR517", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(COL.C_BE_YYYYMM, "BE_YYYYMM")
   Call cls.SetValue(COL.C_YYYYMM, "YYYYMM")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_B_DR_AMT, "B_DR_AMT")
   Call cls.SetValue(COL.C_B_CR_AMT, "B_CR_AMT")
   Call cls.SetValue(COL.C_A_DR_AMT, "A_DR_AMT")
   Call cls.SetValue(COL.C_A_CR_AMT, "A_CR_AMT")
   Call cls.SetValue(COL.C_T_DR_AMT, "T_DR_AMT")
   Call cls.SetValue(COL.C_T_CR_AMT, "T_CR_AMT")
   Call cls.SetValue(COL.C_A_T_DR_AMT, "A_T_DR_AMT")
   Call cls.SetValue(COL.C_A_T_CR_AMT, "A_T_CR_AMT")
   Call cls.SetValue(COL.C_B_T_DR_AMT, "B_T_DR_AMT")
   Call cls.SetValue(COL.C_B_T_CR_AMT, "B_T_CR_AMT")

   Call mArray.Init(COL.C_COUNT)
   For i = 0 To Rowcount - 1
      pdata(COL.C_BE_YYYYMM) = cls.GetValue(COL.C_BE_YYYYMM)
      pdata(COL.C_YYYYMM) = cls.GetValue(COL.C_YYYYMM)
      pdata(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      
      strOrgFullCode = cls.GetValue(COL.C_ORG_FULLCODE)
      If strOrgFullCode <> "" Then
         pdata(COL.C_ORG_FULLCODE) = Format_Org(strOrgFullCode)
      Else
         pdata(COL.C_ORG_FULLCODE) = ""
      End If
            
      pdata(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pdata(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pdata(COL.C_B_DR_AMT) = Format_Money(cls.GetValue(COL.C_B_DR_AMT))
      pdata(COL.C_B_CR_AMT) = Format_Money(cls.GetValue(COL.C_B_CR_AMT))
      pdata(COL.C_A_DR_AMT) = Format_Money(cls.GetValue(COL.C_A_DR_AMT))
      pdata(COL.C_A_CR_AMT) = Format_Money(cls.GetValue(COL.C_A_CR_AMT))
      pdata(COL.C_T_DR_AMT) = Format_Money(cls.GetValue(COL.C_T_DR_AMT))
      pdata(COL.C_T_CR_AMT) = Format_Money(cls.GetValue(COL.C_T_CR_AMT))
      pdata(COL.C_A_T_DR_AMT) = Format_Money(cls.GetValue(COL.C_A_T_DR_AMT))
      pdata(COL.C_A_T_CR_AMT) = Format_Money(cls.GetValue(COL.C_A_T_CR_AMT))
      pdata(COL.C_B_T_DR_AMT) = Format_Money(cls.GetValue(COL.C_B_T_DR_AMT))
      pdata(COL.C_B_T_CR_AMT) = Format_Money(cls.GetValue(COL.C_B_T_CR_AMT))

       If pdata(COL.C_B_DR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_B_DR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_B_DR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_B_CR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_B_CR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_B_CR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_A_DR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_A_DR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_A_DR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_A_CR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_A_CR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_A_CR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_T_DR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_T_DR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_T_DR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_T_CR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_T_CR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_T_CR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_A_T_DR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_A_T_DR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_A_T_DR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_A_T_CR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_A_T_CR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_A_T_CR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_B_T_DR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_B_T_DR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_B_T_DR_AMT) = strMoney(0)
         End If
      End If
      
      If pdata(COL.C_B_T_CR_AMT) <> "-" Then
         strMoney = Split(pdata(COL.C_B_T_CR_AMT), ".")
         If strMoney(1) = "00" Then
            pdata(COL.C_B_T_CR_AMT) = strMoney(0)
         End If
      End If
      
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
Dim strDetail As String
Dim dblBDrAmt As Double
Dim dblBCrAmt As Double
Dim dblBBalanceAmt As Double
Dim dblADrAmt As Double
Dim dblACrAmt As Double
Dim dblABalanceAmt As Double
Dim dblTDrAmt As Double
Dim dblTCrAmt As Double
Dim dblTBalanceAmt As Double
Dim dblATDrAmt As Double
Dim dblATCrAmt As Double
Dim dblATBalanceAmt As Double
Dim dblBTDrAmt As Double
Dim dblBTCrAmt As Double
Dim dblBTBalanceAmt As Double
Dim intDigit As Integer

Dim sTmpOrg As String

   Operate = False
      With mvsp
      HEAD_FORMAT = "<5|<5|^50|<10|^30;"
      DETAIL_FORMAT = "^5|<15|>8|>8|>8|>8|>8|>8|>8|>8|>8|>8;"
      DETAIL_FORMAT_AMT = "^0|>20|>8|>8|>8|>8|>8|>8|>8|>8|>8|>8;"
      COLUMN_FORMAT = "^5|^15|^16|^0|^16|^0|^16|^0|^16|^0|^16|^!0;"
      COLUMN_FORMAT2 = "^5|^15|^8|^8|^8|^8|^8|^8|^8|^8|^8|^!8;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errcode)

'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll

         dblBDrAmt = 0
         dblBCrAmt = 0
         dblADrAmt = 0
         dblACrAmt = 0
         dblTDrAmt = 0
         dblTCrAmt = 0
         dblATDrAmt = 0
         dblATCrAmt = 0
         dblBTDrAmt = 0
         dblBTCrAmt = 0
         
         If Not mArray.ItemCount > 0 Then
            .EndDoc
            GoTo BEFORE_EXIT
         End If

         For i = 1 To mArray.ItemCount
            
            If sTmpOrg <> mArray(i, COL.C_ORG_FULLCODE) And sTmpOrg <> "" Then
               dblBDrAmt = 0
               dblBCrAmt = 0
               dblADrAmt = 0
               dblACrAmt = 0
               dblTDrAmt = 0
               dblTCrAmt = 0
               dblATDrAmt = 0
               dblATCrAmt = 0
               dblBTDrAmt = 0
               dblBTCrAmt = 0
               .NewPage
            End If
            
            sTmpOrg = mArray(i, COL.C_ORG_FULLCODE)

            strDetail = mArray(i, COL.C_ACC_CODE) & "|" & mArray(i, COL.C_ACC_NAME) & "|" & _
                               mArray(i, COL.C_B_DR_AMT) & "|" & mArray(i, COL.C_B_CR_AMT) & "|" & _
                               mArray(i, COL.C_A_DR_AMT) & "|" & mArray(i, COL.C_A_CR_AMT) & "|" & _
                               mArray(i, COL.C_T_DR_AMT) & "|" & mArray(i, COL.C_T_CR_AMT) & "|" & _
                               mArray(i, COL.C_A_T_DR_AMT) & "|" & mArray(i, COL.C_A_T_CR_AMT) & "|" & _
                               mArray(i, COL.C_B_T_DR_AMT) & "|" & mArray(i, COL.C_B_T_CR_AMT)

            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0.9|0|0|0|0|0|0|0|0|0|0")

            dblBDrAmt = dblBDrAmt + CDbl(Unformat_Money(mArray(i, COL.C_B_DR_AMT)))
            dblBCrAmt = dblBCrAmt + CDbl(Unformat_Money(mArray(i, COL.C_B_CR_AMT)))
            dblADrAmt = dblADrAmt + CDbl(Unformat_Money(mArray(i, COL.C_A_DR_AMT)))
            dblACrAmt = dblACrAmt + CDbl(Unformat_Money(mArray(i, COL.C_A_CR_AMT)))
            dblTDrAmt = dblTDrAmt + CDbl(Unformat_Money(mArray(i, COL.C_T_DR_AMT)))
            dblTCrAmt = dblTCrAmt + CDbl(Unformat_Money(mArray(i, COL.C_T_CR_AMT)))
            dblATDrAmt = dblATDrAmt + CDbl(Unformat_Money(mArray(i, COL.C_A_T_DR_AMT)))
            dblATCrAmt = dblATCrAmt + CDbl(Unformat_Money(mArray(i, COL.C_A_T_CR_AMT)))
            dblBTDrAmt = dblBTDrAmt + CDbl(Unformat_Money(mArray(i, COL.C_B_T_DR_AMT)))
            dblBTCrAmt = dblBTCrAmt + CDbl(Unformat_Money(mArray(i, COL.C_B_T_CR_AMT)))
            
'            If mArray(i, COL.C_ORG_FULLCODE) <> mArray(i + 1, COL.C_ORG_FULLCODE) Then
            If i = mArray.ItemCount Then
'               dblBBalanceAmt = dblBDrAmt - dblBCrAmt
'               dblABalanceAmt = dblADrAmt - dblACrAmt
'               dblTBalanceAmt = dblTDrAmt - dblTCrAmt
'               dblATBalanceAmt = dblATDrAmt - dblATCrAmt
'               dblBTBalanceAmt = dblBTDrAmt - dblBTCrAmt
            
               .FontBold = False
               strDetail = "|รวม|"
               
               If InStr(1, str(dblBDrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblBDrAmt), intDigit) & "|"
                             
               If InStr(1, str(dblBCrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblBCrAmt), intDigit) & "|"
               
               If InStr(1, str(dblADrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblADrAmt), intDigit) & "|"
               
               If InStr(1, str(dblACrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblACrAmt), intDigit) & "|"
               
               If InStr(1, str(dblTDrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblTDrAmt), intDigit) & "|"
               
               If InStr(1, str(dblTCrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblTCrAmt), intDigit) & "|"
               
               If InStr(1, str(dblATDrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblATDrAmt), intDigit) & "|"
               
               If InStr(1, str(dblATCrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblATCrAmt), intDigit) & "|"
               
               If InStr(1, str(dblBTDrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblBTDrAmt), intDigit) & "|"
               
               If InStr(1, str(dblBTCrAmt), ".") = 0 Then
                  intDigit = 0
               Else
                  intDigit = 2
               End If
               strDetail = strDetail & Format_Money(str(dblBTCrAmt), intDigit) & "|"

               
               Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
               .currentY = .currentY + 100
               Call DrawUnderline(mvsp, "D", DETAIL_FORMAT_AMT, 3, 12)
               .currentY = .currentY - 100
               .FontBold = False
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
