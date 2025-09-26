VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR328"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR328"
Private Const SCREEN_ID = "ACCR328"
Private Const TITLE_NAME = "ทะเบียนคุมจ่ายเช็ค"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"

Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private sLAST_DATE As String
Private mBookBankType As String

Dim RowCount As Long
Dim tmpi As Long
Dim tmphead As String

Private Enum col
   C_CHEQUE_DATE
   C_CHEQUE_NO
   C_PAYEE
   C_CHEQUE_AMT
   C_RECEIVE_NAME
   C_PAY_DATE
   C_SIGN_NAME
   C_REMARK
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
   Set mCArray = Nothing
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
    
  Call GetData(errcode)
   If errcode = RET_OK Or errcode = RET_DATA_NOT_FOUND Then
      Call PrintDetail
      Previews = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim RowCount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.Init(col.C_COUNT)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_FR", DateDMY2YMD(mParam("CHEQUE_DATE_FR"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_TO", DateDMY2YMD(mParam("CHEQUE_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_FR", mParam("CHEQUE_NO_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_TO", mParam("CHEQUE_NO_TO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR328", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

    'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, col.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(col.C_CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(col.C_CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(col.C_PAYEE, "PAYEE")
   Call cls.SetValue(col.C_CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(col.C_RECEIVE_NAME, "RECEIVE_NAME")
   Call cls.SetValue(col.C_PAY_DATE, "PAY_DATE")
   Call cls.SetValue(col.C_SIGN_NAME, "SIGN_NAME")
   Call cls.SetValue(col.C_REMARK, "REMARK")
    
   Call mCArray.Init(col.C_COUNT)
   For i = 0 To RowCount - 1
      ReDim pData(col.C_COUNT) As String
      ReDim pData(0 To col.C_COUNT) As String
      pData(col.C_CHEQUE_DATE) = ThaiDate(cls.GetValue(col.C_CHEQUE_DATE))
      pData(col.C_CHEQUE_NO) = cls.GetValue(col.C_CHEQUE_NO)
      pData(col.C_PAYEE) = cls.GetValue(col.C_PAYEE)
      pData(col.C_CHEQUE_AMT) = Format_Number(cls.GetValue(col.C_CHEQUE_AMT))
      pData(col.C_RECEIVE_NAME) = cls.GetValue(col.C_RECEIVE_NAME)
      pData(col.C_PAY_DATE) = ThaiDate(cls.GetValue(col.C_PAY_DATE))
      pData(col.C_SIGN_NAME) = cls.GetValue(col.C_SIGN_NAME)
      pData(col.C_REMARK) = cls.GetValue(col.C_REMARK)
      mCArray.Add pData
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

Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim pcol() As Long
Dim strDetail As String
Dim count As Long
Dim totalChequeAmt As Double

Dim cancelColNum As Integer

Dim Madj As String
Dim tbbSetting As TableBorderSettings

Dim tmpHeight As Double

     With mvsp
      COLUMN_FORMAT = "^9|^9|^24|^14|^10|^9|^10|^!15;"
      DETAIL_FORMAT = "^9|^9|<24|>14|^10|^9|^10|<!15;"
     
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .AutoRTF = False

      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////
       .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mCArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      .TableBorder = tbAll
      .FontBold = G_FONTBOLDDETAIL
      
      For i = 1 To mCArray.ItemCount
         strDetail = mCArray(i, col.C_CHEQUE_DATE) & "|" & mCArray(i, col.C_CHEQUE_NO) & "|" & _
                              mCArray(i, col.C_PAYEE) & "|" & mCArray(i, col.C_CHEQUE_AMT) & "|" & _
                              mCArray(i, col.C_RECEIVE_NAME) & "|" & mCArray(i, col.C_PAY_DATE) & "|" & _
                              mCArray(i, col.C_SIGN_NAME) & "|" & mCArray(i, col.C_REMARK)
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0.95|0|0|0|0|0")
      Next i

         
'      .FontBold = True
'      strDetail = "|รวมทั้งสิ้น|||" & Format_Money(str(totCfDrAmt)) & "|" & Format_Money(str(totCfCrAmt))
'
'      Call .AddTable_MAdj("^8|>38|^8|<20|>13|>13;", strDetail, pcol, "0|0.95|0|0|0|0")
      
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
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
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกล ของกรมทางหลวง|;", pcol())
      
      .StartTable
         Call .AddTable("^25|^50|>25|;", "", "|ทะเบียนคุมจ่ายเช็ค|วันที่พิมพ์" & GetServerUserDate(True) & ";", pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
     
      Call .AddTable("^100|;", "", mParam("ORG_NAME") & "|;", pcol())
      
      .FontSize = G_FONTSIZETOP - 4
      strFormat = "เงื่อนไข : "
      If mParam("CHEQUE_DATE_TO") <> mParam("CHEQUE_DATE_FR") Then
            strFormat = strFormat & "วันที่จัดทำเช็คตั้งแต่ " & mParam("CHEQUE_DATE_FR") & " ถึง " & mParam("CHEQUE_DATE_TO")
      Else
            strFormat = strFormat & "วันที่จัดทำเช็ค " & mParam("CHEQUE_DATE_FR")
      End If
      
      If mParam("CHEQUE_NO_FR") <> "" Then
         If mParam("CHEQUE_NO_TO") <> mParam("CHEQUE_NO_FR") Then
               strFormat = strFormat & ", เลขที่เช็คตั้งแต่ " & mParam("CHEQUE_NO_FR") & " ถึง " & mParam("CHEQUE_NO_TO")
         Else
               strFormat = strFormat & ", เลขที่เช็ค " & mParam("CHEQUE_NO_FR")
         End If
      End If
      
      Call .AddTable("<100|;", "", strFormat & "|;", pcol())
      Call PrintHeader(mBookBankType)
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader(ByVal pBookBankType As String)
On Error GoTo ErrHandle


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim strprint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   COLUMN_FORMAT = "^9|^9|^24|^14|^10|^9|^10|^!15;"
 
   strprint = "วัน เดือน ปี|เลขที่เช็ค|จ่ายให้|จำนวนเงิน|ลงชื่อผู้รับเช็ค|วันที่รับเช็ค|ลงชื่อผู้จ่ายเช็ค|หมายเหตุ;"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub








