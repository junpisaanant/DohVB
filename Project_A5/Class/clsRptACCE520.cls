VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCE520"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานแบบ EF20 "
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT     As String
Private COLUMN_FORMAT   As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT   As String
Private FOOTER_FORMAT   As String

Private mArray  As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam          As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage     As Boolean
Private mblnBfooter     As Boolean
Private mFlagSortItem   As Boolean
Private SCREEN_ID       As String
Private MODULE_NAME     As String
Private mCurOrgName As String
Dim strPrint  As String
Dim pcol()  As Long
Dim OldEQTypeCode       As String
Dim OldRentCode         As String
Dim totCfDrAmt          As Double
Dim totCfCrAmt          As Double

Dim CurrentSeqName As String

Dim dbl_before_dr As Double
Dim dbl_before_cr As Double
Dim dbl_october_dr As Double
Dim dbl_october_cr As Double
Dim dbl_november_dr As Double
Dim dbl_november_cr As Double
Dim dbl_december_dr As Double
Dim dbl_december_cr As Double
Dim dbl_january_dr As Double
Dim dbl_january_cr As Double
Dim dbl_febuary_dr As Double
Dim dbl_febuary_cr As Double
Dim dbl_march_dr As Double
Dim dbl_march_cr As Double
Dim dbl_april_dr As Double
Dim dbl_april_cr As Double
Dim dbl_may_dr As Double
Dim dbl_may_cr As Double
Dim dbl_june_dr As Double
Dim dbl_june_cr As Double
Dim dbl_july_dr As Double
Dim dbl_july_cr As Double
Dim dbl_august_dr As Double
Dim dbl_august_cr As Double
Dim dbl_september_dr As Double
Dim dbl_september_cr As Double
Dim dbl_after_dr As Double
Dim dbl_after_cr As Double
Dim dbl_bal_dr_amt As Double
Dim dbl_bal_cr_amt As Double
Dim dbl_close_dr As Double
Dim dbl_close_cr As Double
Dim dbl_after_last_dr As Double
Dim dbl_after_last_cr As Double


Private Enum ECOL
      C_ACC_CODE
      C_ACC_NAME
      C_BEFORE_DR_AMT
      C_BEFORE_CR_AMT
      C_OCTOBER_DR_AMT
      C_OCTOBER_CR_AMT
      C_NOVEMBER_DR_AMT
      C_NOVEMBER_CR_AMT
      C_DECEMBER_DR_AMT
      C_DECEMBER_CR_AMT
      C_JANUARY_DR_AMT
      C_JANUARY_CR_AMT
      C_FEBUARY_DR_AMT
      C_FEBUARY_CR_AMT
      C_MARCH_DR_AMT
      C_MARCH_CR_AMT
      C_APRIL_DR_AMT
      C_APRIL_CR_AMT
      C_MAY_DR_AMT
      C_MAY_CR_AMT
      C_JUNE_DR_AMT
      C_JUNE_CR_AMT
      C_JULY_DR_AMT
      C_JULY_CR_AMT
      C_AUGUST_DR_AMT
      C_AUGUST_CR_AMT
      C_SEPTEMBER_DR_AMT
      C_SEPTEMBER_CR_AMT
      C_AFTER_DR_AMT
      C_AFTER_CR_AMT
      C_BAL_DR_AMT
      C_BAL_CR_AMT
      C_CLOSE_DR_AMT
      C_CLOSE_CR_AMT
      C_AFTER_LAST_DR
      C_AFTER_LAST_CR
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

   '      Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
   On Error GoTo ErrHandle
   Dim TextAlign     As TextAlignSettings
   Dim blnFItalic    As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold      As Boolean
   Dim intFSize      As Integer
   Dim tblBorder     As TableBorderSettings
   Dim strBudget     As String
   Dim strDate       As String
   Dim pcol()        As Long
   Dim strFormat     As String
   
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

      
      HEAD_FORMAT = "<100|^0;"
      Call .AddTable(HEAD_FORMAT, "", "รายงานแบบ EF20 (เปรียบเทียบ 12 เดือน)|", pcol())
      
      HEAD_FORMAT = "<100|<0;"
      Call .AddTable(HEAD_FORMAT, "", "เงื่อนไข : ปีงบระมาณ " & mParam("BUDGET_YEAR") & ", หน่วยงาน " & mParam("ORG_CODE") & " " & mParam("ORG_NAME") & "|", pcol())
   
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

   Dim pcol()    As Long
   Dim tbdTemp    As TableBorderSettings
   Dim pstrBgYear As String
   Dim stBgYear As Integer
   Dim startYear As String

   Dim sTableHead As String
   Dim dblTmpCurY As Double
   Dim i  As Long

   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   
   mvsp.TableBorder = tbColumns
   
   pstrBgYear = mParam("BUDGET_YEAR")
   stBgYear = CInt(Mid$(pstrBgYear, 3, 2)) - 1

   strPrint = "รหัสบัญชี|ชื่อบัญชี|ยอดยกมา" & vbCrLf & "Dr.|ยอดยกมา" & vbCrLf & "Cr.|" & _
                   "ต.ค. " & stBgYear & vbCrLf & " Dr. | ต.ค. " & stBgYear & vbCrLf & _
                   " Cr. | พ.ย. " & stBgYear & vbCrLf & " Dr. | พ.ย. " & stBgYear & vbCrLf & _
                   " Cr. | ธ.ค. " & stBgYear & vbCrLf & " Dr. | ธ.ค. " & stBgYear & vbCrLf & _
                   " Cr. | ม.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | ม.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & _
                   " Cr. | ก.พ. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | ก.พ. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & _
                   " Cr. | มี.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | มี.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & _
                   " Cr. | เม.ย. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | เม.ย. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & _
                   " Cr. | พ.ค." & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | พ.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & _
                   " Cr. | มิ.ย " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | มิ.ย. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & _
                   " Cr. | ก.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | ก.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & _
                   " Cr. | ส.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | ส.ค. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & _
                   " Cr. | ก.ย. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Dr. | ก.ย. " & Mid$(pstrBgYear, 3, 2) & vbCrLf & " Cr. " & _
                   "|ยอดสะสม (ไม่รวมยอดยกมา)" & vbCrLf & "Dr.|ยอดสะสม (ไม่รวมยอดยกมา)" & vbCrLf & "Cr." & _
                   "|ยอดสะสม  (รวมยอดยกมา)" & vbCrLf & "Dr.|ยอดสะสม (รวมยอดยกมา)" & vbCrLf & "Cr." & _
                   "|ยอดสะสมหลังปิดบัญชีสิ้นปี" & vbCrLf & "Dr.|ยอดสะสมหลังปิดบัญชีสิ้นปี" & vbCrLf & "Cr."

'"|ยอดปิดบัญชีสิ้นปี Dr.|ยอดปิดบัญชีสิ้นปี Cr." &
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol, "")

  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
    Dim rcode As Long
    Dim pSASD As Long
    Dim RowCount As Long
    Dim i As Long
    Dim pData(0 To ECOL.C_COUNT) As String
    Dim cls As clsPipeData
    Dim strTemp As String
    

    dbl_before_dr = 0
    dbl_before_cr = 0
    dbl_october_dr = 0
    dbl_october_cr = 0
    dbl_november_dr = 0
    dbl_november_cr = 0
    dbl_december_dr = 0
    dbl_december_cr = 0
    dbl_january_dr = 0
    dbl_january_cr = 0
    dbl_febuary_dr = 0
    dbl_febuary_cr = 0
    dbl_march_dr = 0
    dbl_march_cr = 0
    dbl_april_dr = 0
    dbl_april_cr = 0
    dbl_may_dr = 0
    dbl_may_cr = 0
    dbl_june_dr = 0
    dbl_june_cr = 0
    dbl_july_dr = 0
    dbl_july_cr = 0
    dbl_august_dr = 0
    dbl_august_cr = 0
    dbl_september_dr = 0
    dbl_september_cr = 0
    dbl_after_dr = 0
    dbl_after_cr = 0
    dbl_bal_dr_amt = 0
    dbl_bal_cr_amt = 0
    dbl_close_dr = 0
    dbl_close_cr = 0
    dbl_after_last_dr = 0
    dbl_after_last_cr = 0
    
   Dim sTmpNo As String

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT

   If mParam("ORG_ID") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_BG_FLAG", mParam("CLOSE_BG_FLAG")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_RepACCR520", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set mArray = New CgrdArray
   Call mArray.Init(ECOL.C_COUNT)

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, ECOL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(ECOL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(ECOL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(ECOL.C_OCTOBER_DR_AMT, "OCTOBER_DR_AMT")
   Call cls.SetValue(ECOL.C_OCTOBER_CR_AMT, "OCTOBER_CR_AMT")
   Call cls.SetValue(ECOL.C_NOVEMBER_DR_AMT, "NOVEMBER_DR_AMT")
   Call cls.SetValue(ECOL.C_NOVEMBER_CR_AMT, "NOVEMBER_CR_AMT")
   Call cls.SetValue(ECOL.C_DECEMBER_DR_AMT, "DECEMBER_DR_AMT")
   Call cls.SetValue(ECOL.C_DECEMBER_CR_AMT, "DECEMBER_CR_AMT")
   Call cls.SetValue(ECOL.C_BEFORE_DR_AMT, "BEFORE_DR_AMT")
   Call cls.SetValue(ECOL.C_BEFORE_CR_AMT, "BEFORE_CR_AMT")
   Call cls.SetValue(ECOL.C_JANUARY_DR_AMT, "JANUARY_DR_AMT")
   Call cls.SetValue(ECOL.C_JANUARY_CR_AMT, "JANUARY_CR_AMT")
   Call cls.SetValue(ECOL.C_FEBUARY_DR_AMT, "FEBUARY_DR_AMT")
   Call cls.SetValue(ECOL.C_FEBUARY_CR_AMT, "FEBUARY_CR_AMT")
   Call cls.SetValue(ECOL.C_MARCH_DR_AMT, "MARCH_DR_AMT")
   Call cls.SetValue(ECOL.C_MARCH_CR_AMT, "MARCH_CR_AMT")
   Call cls.SetValue(ECOL.C_APRIL_DR_AMT, "APRIL_DR_AMT")
   Call cls.SetValue(ECOL.C_APRIL_CR_AMT, "APRIL_CR_AMT")
   Call cls.SetValue(ECOL.C_MAY_DR_AMT, "MAY_DR_AMT")
   Call cls.SetValue(ECOL.C_MAY_CR_AMT, "MAY_CR_AMT")
   Call cls.SetValue(ECOL.C_JUNE_DR_AMT, "JUNE_DR_AMT")
   Call cls.SetValue(ECOL.C_JUNE_CR_AMT, "JUNE_CR_AMT")
   Call cls.SetValue(ECOL.C_JULY_DR_AMT, "JULY_DR_AMT")
   Call cls.SetValue(ECOL.C_JULY_CR_AMT, "JULY_CR_AMT")
   Call cls.SetValue(ECOL.C_AUGUST_DR_AMT, "AUGUST_DR_AMT")
   Call cls.SetValue(ECOL.C_AUGUST_CR_AMT, "AUGUST_CR_AMT")
   Call cls.SetValue(ECOL.C_SEPTEMBER_DR_AMT, "SEPTEMBER_DR_AMT")
   Call cls.SetValue(ECOL.C_SEPTEMBER_CR_AMT, "SEPTEMBER_CR_AMT")
   Call cls.SetValue(ECOL.C_AFTER_DR_AMT, "AFTER_DR_AMT")
   Call cls.SetValue(ECOL.C_AFTER_CR_AMT, "AFTER_CR_AMT")
   Call cls.SetValue(ECOL.C_BAL_DR_AMT, "BAL_DR_AMT")
   Call cls.SetValue(ECOL.C_BAL_CR_AMT, "BAL_CR_AMT")
   Call cls.SetValue(ECOL.C_CLOSE_DR_AMT, "CLOSE_DR_AMT")
   Call cls.SetValue(ECOL.C_CLOSE_CR_AMT, "CLOSE_CR_AMT")
   Call cls.SetValue(ECOL.C_AFTER_LAST_DR, "AFTER_LAST_DR")
   Call cls.SetValue(ECOL.C_AFTER_LAST_CR, "AFTER_LAST_CR")

   For i = 1 To RowCount
      pData(ECOL.C_ACC_CODE) = cls.GetValue(ECOL.C_ACC_CODE)
      pData(ECOL.C_ACC_NAME) = cls.GetValue(ECOL.C_ACC_NAME)
      
      strTemp = cls.GetValue(ECOL.C_BEFORE_DR_AMT)
      dbl_before_dr = dbl_before_dr + CDbl(strTemp)
      pData(ECOL.C_BEFORE_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_BEFORE_CR_AMT)
      dbl_before_cr = dbl_before_cr + CDbl(strTemp)
      pData(ECOL.C_BEFORE_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_OCTOBER_DR_AMT)
      dbl_october_dr = dbl_october_dr + CDbl(strTemp)
      pData(ECOL.C_OCTOBER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_OCTOBER_CR_AMT)
      dbl_october_cr = dbl_october_cr + CDbl(strTemp)
      pData(ECOL.C_OCTOBER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_NOVEMBER_DR_AMT)
      dbl_november_dr = dbl_november_dr + CDbl(strTemp)
      pData(ECOL.C_NOVEMBER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_NOVEMBER_CR_AMT)
      dbl_november_cr = dbl_november_cr + CDbl(strTemp)
      pData(ECOL.C_NOVEMBER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_DECEMBER_DR_AMT)
      dbl_december_dr = dbl_december_dr + CDbl(strTemp)
      pData(ECOL.C_DECEMBER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_DECEMBER_CR_AMT)
      dbl_december_cr = dbl_december_cr + CDbl(strTemp)
      pData(ECOL.C_DECEMBER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JANUARY_DR_AMT)
      dbl_january_dr = dbl_january_dr + CDbl(strTemp)
      pData(ECOL.C_JANUARY_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JANUARY_CR_AMT)
      dbl_january_cr = dbl_january_cr + CDbl(strTemp)
      pData(ECOL.C_JANUARY_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_FEBUARY_DR_AMT)
      dbl_febuary_dr = dbl_febuary_dr + CDbl(strTemp)
      pData(ECOL.C_FEBUARY_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_FEBUARY_CR_AMT)
      dbl_febuary_cr = dbl_febuary_cr + CDbl(strTemp)
      pData(ECOL.C_FEBUARY_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_MARCH_DR_AMT)
      dbl_march_dr = dbl_march_dr + CDbl(strTemp)
      pData(ECOL.C_MARCH_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_MARCH_CR_AMT)
      dbl_march_cr = dbl_march_cr + CDbl(strTemp)
      pData(ECOL.C_MARCH_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_APRIL_DR_AMT)
      dbl_april_dr = dbl_april_dr + CDbl(strTemp)
      pData(ECOL.C_APRIL_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_APRIL_CR_AMT)
      dbl_april_cr = dbl_april_cr + CDbl(strTemp)
      pData(ECOL.C_APRIL_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_MAY_DR_AMT)
      dbl_may_dr = dbl_may_dr + CDbl(strTemp)
      pData(ECOL.C_MAY_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_MAY_CR_AMT)
      dbl_may_cr = dbl_may_cr + CDbl(strTemp)
      pData(ECOL.C_MAY_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JUNE_DR_AMT)
      dbl_june_dr = dbl_june_dr + CDbl(strTemp)
      pData(ECOL.C_JUNE_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JUNE_CR_AMT)
      dbl_june_cr = dbl_june_cr + CDbl(strTemp)
      pData(ECOL.C_JUNE_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JULY_DR_AMT)
      dbl_july_dr = dbl_july_dr + CDbl(strTemp)
      pData(ECOL.C_JULY_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JULY_CR_AMT)
      dbl_july_cr = dbl_july_cr + CDbl(strTemp)
      pData(ECOL.C_JULY_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AUGUST_DR_AMT)
      dbl_august_dr = dbl_august_dr + CDbl(strTemp)
      pData(ECOL.C_AUGUST_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AUGUST_CR_AMT)
      dbl_august_cr = dbl_august_cr + CDbl(strTemp)
      pData(ECOL.C_AUGUST_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_SEPTEMBER_DR_AMT)
      dbl_september_dr = dbl_september_dr + CDbl(strTemp)
      pData(ECOL.C_SEPTEMBER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_SEPTEMBER_CR_AMT)
      dbl_september_cr = dbl_september_cr + CDbl(strTemp)
      pData(ECOL.C_SEPTEMBER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AFTER_DR_AMT)
      dbl_after_dr = dbl_after_dr + CDbl(strTemp)
      pData(ECOL.C_AFTER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AFTER_CR_AMT)
      dbl_after_cr = dbl_after_cr + CDbl(strTemp)
      pData(ECOL.C_AFTER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_BAL_DR_AMT)
      dbl_bal_dr_amt = dbl_bal_dr_amt + CDbl(strTemp)
      pData(ECOL.C_BAL_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_BAL_CR_AMT)
      dbl_bal_cr_amt = dbl_bal_cr_amt + CDbl(strTemp)
      pData(ECOL.C_BAL_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_CLOSE_DR_AMT)
      dbl_close_dr = dbl_close_dr + CDbl(strTemp)
      pData(ECOL.C_CLOSE_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_CLOSE_CR_AMT)
      dbl_close_cr = dbl_close_cr + CDbl(strTemp)
      pData(ECOL.C_CLOSE_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AFTER_LAST_DR)
      dbl_after_last_dr = dbl_after_last_dr + CDbl(strTemp)
      pData(ECOL.C_AFTER_LAST_DR) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AFTER_LAST_CR)
      dbl_after_last_cr = dbl_after_last_cr + CDbl(strTemp)
      pData(ECOL.C_AFTER_LAST_CR) = Format_Money(strTemp)
      
      mArray.Add pData
   Next i

    pData(ECOL.C_ACC_CODE) = ""
    pData(ECOL.C_ACC_NAME) = "รวมทั้งสิ้น"
    pData(ECOL.C_BEFORE_DR_AMT) = Format_Money(str(dbl_before_dr))
    pData(ECOL.C_BEFORE_CR_AMT) = Format_Money(str(dbl_before_cr))
    pData(ECOL.C_OCTOBER_DR_AMT) = Format_Money(str(dbl_october_dr))
    pData(ECOL.C_OCTOBER_CR_AMT) = Format_Money(str(dbl_october_cr))
    pData(ECOL.C_NOVEMBER_DR_AMT) = Format_Money(str(dbl_november_dr))
    pData(ECOL.C_NOVEMBER_CR_AMT) = Format_Money(str(dbl_november_cr))
    pData(ECOL.C_DECEMBER_DR_AMT) = Format_Money(str(dbl_december_dr))
    pData(ECOL.C_DECEMBER_CR_AMT) = Format_Money(str(dbl_december_cr))
    pData(ECOL.C_JANUARY_DR_AMT) = Format_Money(str(dbl_january_dr))
    pData(ECOL.C_JANUARY_CR_AMT) = Format_Money(str(dbl_january_cr))
    pData(ECOL.C_FEBUARY_DR_AMT) = Format_Money(str(dbl_febuary_dr))
    pData(ECOL.C_FEBUARY_CR_AMT) = Format_Money(str(dbl_febuary_cr))
    pData(ECOL.C_MARCH_DR_AMT) = Format_Money(str(dbl_march_dr))
    pData(ECOL.C_MARCH_CR_AMT) = Format_Money(str(dbl_march_cr))
    pData(ECOL.C_APRIL_DR_AMT) = Format_Money(str(dbl_april_dr))
    pData(ECOL.C_APRIL_CR_AMT) = Format_Money(str(dbl_april_cr))
    pData(ECOL.C_MAY_DR_AMT) = Format_Money(str(dbl_may_dr))
    pData(ECOL.C_MAY_CR_AMT) = Format_Money(str(dbl_may_cr))
    pData(ECOL.C_JUNE_DR_AMT) = Format_Money(str(dbl_june_dr))
    pData(ECOL.C_JUNE_CR_AMT) = Format_Money(str(dbl_june_cr))
    pData(ECOL.C_JULY_DR_AMT) = Format_Money(str(dbl_july_dr))
    pData(ECOL.C_JULY_CR_AMT) = Format_Money(str(dbl_july_cr))
    pData(ECOL.C_AUGUST_DR_AMT) = Format_Money(str(dbl_august_dr))
    pData(ECOL.C_AUGUST_CR_AMT) = Format_Money(str(dbl_august_cr))
    pData(ECOL.C_SEPTEMBER_DR_AMT) = Format_Money(str(dbl_september_dr))
    pData(ECOL.C_SEPTEMBER_CR_AMT) = Format_Money(str(dbl_september_cr))
    pData(ECOL.C_AFTER_DR_AMT) = Format_Money(str(dbl_after_dr))
    pData(ECOL.C_AFTER_CR_AMT) = Format_Money(str(dbl_after_cr))
    pData(ECOL.C_BAL_DR_AMT) = Format_Money(str(dbl_bal_dr_amt))
    pData(ECOL.C_BAL_CR_AMT) = Format_Money(str(dbl_bal_cr_amt))
    pData(ECOL.C_CLOSE_DR_AMT) = Format_Money(str(dbl_close_dr))
    pData(ECOL.C_CLOSE_CR_AMT) = Format_Money(str(dbl_close_cr))
    pData(ECOL.C_AFTER_LAST_DR) = Format_Money(str(dbl_after_last_dr))
    pData(ECOL.C_AFTER_LAST_CR) = Format_Money(str(dbl_after_last_cr))
    mArray.Add pData
    
   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstACCE520")
   Err.Raise gErrhandler.LastErrNo, "LstACCE520", gErrhandler.LastErrMsg
End Function


Private Function Operate(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i  As Long
   Dim dblTextHieght As Double
   Dim strDetail     As String
   Dim strTmpMonth   As String
   Dim strTmpDay  As String
   Dim oldOrgCode As String
   Dim sumDrAmt As Double
   Dim sumCrAmt  As Double
   
   Dim j  As Long
   Dim seqCount  As Long

   Operate = False
   With mvsp
      HEAD_FORMAT = "<5|<5|^50|<10|^36;"
      DETAIL_FORMAT = "^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3;"
      COLUMN_FORMAT = "^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3|^3;"
      COLUMN_FORMAT2 = "^8|^52|^10|^18|^!18;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errcode)

      '/////////////////////////////////StartDoc//////////////////////////////////////



      sumDrAmt = 0
      sumCrAmt = 0
        
      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      .TableBorder = tbAll
      .FontBold = G_FONTBOLDDETAIL
     
      mblnNewPage = False
      For i = 1 To mArray.ItemCount
         
         strDetail = mArray(i, ECOL.C_ACC_CODE) & "|" & mArray(i, ECOL.C_ACC_NAME) & "|" & _
                              mArray(i, ECOL.C_BEFORE_DR_AMT) & "|" & mArray(i, ECOL.C_BEFORE_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_OCTOBER_DR_AMT) & "|" & mArray(i, ECOL.C_OCTOBER_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_NOVEMBER_DR_AMT) & "|" & mArray(i, ECOL.C_NOVEMBER_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_DECEMBER_DR_AMT) & "|" & mArray(i, ECOL.C_DECEMBER_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_JANUARY_DR_AMT) & "|" & mArray(i, ECOL.C_JANUARY_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_FEBUARY_DR_AMT) & "|" & mArray(i, ECOL.C_FEBUARY_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_MARCH_DR_AMT) & "|" & mArray(i, ECOL.C_MARCH_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_APRIL_DR_AMT) & "|" & mArray(i, ECOL.C_APRIL_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_MAY_DR_AMT) & "|" & mArray(i, ECOL.C_MAY_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_JUNE_DR_AMT) & "|" & mArray(i, ECOL.C_JUNE_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_JULY_DR_AMT) & "|" & mArray(i, ECOL.C_JULY_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_AUGUST_DR_AMT) & "|" & mArray(i, ECOL.C_AUGUST_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_SEPTEMBER_DR_AMT) & "|" & mArray(i, ECOL.C_SEPTEMBER_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_AFTER_DR_AMT) & "|" & mArray(i, ECOL.C_AFTER_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_BAL_DR_AMT) & "|" & mArray(i, ECOL.C_BAL_CR_AMT) & "|" & _
                              mArray(i, ECOL.C_AFTER_LAST_DR) & "|" & mArray(i, ECOL.C_AFTER_LAST_CR)
                  
'                                                mArray(i, ECOL.C_CLOSE_DR_AMT) & "|" & mArray(i, ECOL.C_CLOSE_CR_AMT) & "|" &

         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
      Next i
 
      .EndDoc
      
'      Call PrintOverlayPageNo(mvsp, , 1250)
      
   End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function









