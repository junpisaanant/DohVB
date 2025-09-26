VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA05_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFA05_1"
Private Const SCREEN_ID = "EMSFA05_1"
Private Const TITLE_NAME = "ใบสั่งซื้อ/จ้าง/เช่า"

Private Enum GCOL
   C_SEQUENCE
   C_QUANTITY
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_MADE_IN
   C_PRICE
   C_TOTAL_PRICE
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_NAME
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_COUNT
End Enum

Private Const COLUMN_FORMAT = "^8|^20|^30|^10|^10|^10|^12;"
Private Const DETAIL_FORMAT = "^8|<20|<30|>10|<10|>10|>12;"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mcArray As CgrdArray
Private mCol() As Long

Private mVatType As String
Private mVatRate As String
Private mVatAmount As String
Private mTotalAmount As String

Private mF128ID As String


' ========== PROPERTY =========='

Public Property Let P_F128_ID(value As String)
   mF128ID = value
End Property

Public Property Set P_VSP(value As SVSP)
   Set mVSP = value
End Property


' ========== CLASS EVENT ========== '

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mcArray = New CgrdArray
   mcArray.init (GCOL.C_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set mcArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


' ========== VSP EVENT ========== '

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   
   With mVSP
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   
   Dim blnFontBold As Boolean
   Dim intFontSize As Integer
   Dim tbsTableBorder As TableBorderSettings
   
   With mVSP
      
      blnFontBold = .FontBold
      intFontSize = .FontSize
      tbsTableBorder = .TableBorder
      
      If mVSP.CurrentPage <> 1 Then
         If mVSP.SaveFile Then
            If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
         End If
      End If
      
      Call PrintReportHeader
      Call PrintTableHeader
      
      mVSP.CancelPrintFile = False
      
      .FontBold = blnFontBold
      .FontSize = intFontSize
      .TableBorder = tbsTableBorder
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


' ========== FUNCTION ========== '

Public Function Preview() As Boolean
On Error GoTo ErrHandle
   
   Preview = False
   
   If Not Operate Then
      GoTo BEFORE_EXIT
   End If

   Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strOrgID As String
   Dim strF128ID As String
   
   GetData = False
   
   strServiceName = "E10_GetF128"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.Org_ID
   strF128ID = mF128ID
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mVatType = SASDGetValue(gSaSc, lngSout, "VAT_TYPE")
   mVatRate = SASDGetValue(gSaSc, lngSout, "VAT_RATE")
   mVatAmount = Format_Number(SASDGetValue(gSaSc, lngSout, "VAT_AMOUNT"), 2, True)
   mTotalAmount = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT"), 2, True)
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))

   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_SEQUENCE, "F128_ORDER_N")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_PRICE, "PRICE")
      Call .SetValue(GCOL.C_MADE_IN, "MADE_IN")

      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = .GetValue(GCOL.C_SEQUENCE)
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0, True)
         strData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE), 2, True)
         strData(GCOL.C_MADE_IN) = .GetValue(GCOL.C_MADE_IN)
         strData(GCOL.C_TOTAL_PRICE) = Format_Number(CDbl(strData(GCOL.C_PRICE)) * CDbl(strData(GCOL.C_QUANTITY)), 2, True)

         If Not mcArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String

   Operate = False
   
   With mVSP
      If Not GetData() Then
         GoTo BEFORE_EXIT
      End If
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = orPortrait
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .StartDoc (True)
      
      Call PrintTableDetail
      Call PrintDetailSummary
      
      .EndDoc
      
   End With

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintReportHeader()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   
   With mVSP
      
      .TableBorder = tbNone
      
      strFormat = "^20|^60|^20;"
      strPrint = "|" & TITLE_NAME & "|;"
      .StartTable
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 2)
      .EndTable
      
      .FreeLine
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableHeader()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   Dim dblStartY As Double
   
   With mVSP
      
      .TableBorder = tbAll
      
      strFormat = COLUMN_FORMAT
      strPrint = "ลำดับที่|รหัส GPSC / รหัสพัสดุเดิม|รายละเอียดพัสดุ|จำนวนที่สั่ง|หน่วย|ราคาต่อหน่วย|มูลค่ารวม;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintTableHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableDetail()
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim i As Integer
   
   With mVSP
      
      .TableBorder = tbAll
      
      strFormat = DETAIL_FORMAT
      For i = 1 To mcArray.ItemCount
         strPrint = mcArray(i, GCOL.C_SEQUENCE) & "|" _
                        & mcArray(i, GCOL.C_OFFICE_MAT_CODE) & "|" _
                        & ConcatOffMatDetail(, mcArray(i, GCOL.C_OFFICE_MAT_NAME), mcArray(i, GCOL.C_OFFICE_MAT_MAKE_NAME), mcArray(i, GCOL.C_MADE_IN)) & "|" _
                        & mcArray(i, GCOL.C_QUANTITY) & "|" _
                        & mcArray(i, GCOL.C_UNIT_SHORT_NAME) & "|" _
                        & mcArray(i, GCOL.C_PRICE) & "|" _
                        & mcArray(i, GCOL.C_TOTAL_PRICE) & ";"
         
         If i + 1 > mcArray.ItemCount Then
            If Not CheckReportHeight(strPrint) Then
               .NewPage
            End If
         End If
         Call .AddTable_MAdj(strFormat, strPrint, mCol, "0|0.9|0.9|0|0|0|0")
      Next i
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintTableDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetailSummary()
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim blnFontBold As Boolean
   Dim dblStartY As Double
   
   With mVSP
      
      .TableBorder = tbAll
      
      strFormat = "^0|^0|^0|^0|^0|>88|>12;"
      strPrint = "|||||ภาษีมูลค่าเพิ่ม  " & mVatRate & "  %|" & mVatAmount & ";"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      blnFontBold = .FontBold
      .FontBold = True
      strFormat = "<8|<80|^0|^0|^0|^0|>12;"
      strPrint = "รวมเงิน|" & ConvertBathtoString(CDbl(mTotalAmount)) & "|||||" & mTotalAmount & ";"
      Call .AddTable(strFormat, "", strPrint, mCol)
      .FontBold = blnFontBold
      
      strFormat = "<100|;"
      strPrint = "หมายเหตุ|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .TableBorder = tbNone
      dblStartY = .currentY
      
      strFormat = "^0|^0|^58|^0|^0|^42|^0;"
      strPrint = "||(ลงชื่อ)|||(ลงชื่อ)|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strPrint = "||||||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 8, dblStartY, .currentY)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 7)
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailSummary")
   Err.Raise gErrhandler.LastErrNo, "PrintDetailSummary", gErrhandler.LastErrMsg
End Sub

Private Function CheckReportHeight(pPrint As String) As Boolean
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim dblTextHeight As Double
   Dim blnFontBold As Boolean
   
   CheckReportHeight = False
   
   With mVSP
      
      dblTextHeight = 0
      
      strFormat = DETAIL_FORMAT
      strPrint = pPrint
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      strFormat = "^0|^0|^0|^0|^0|>88|>12;"
      strPrint = "|||||ภาษีมูลค่าเพิ่ม  " & mVatRate & "  %|" & mVatAmount & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      blnFontBold = .FontBold
      .FontBold = True
      strFormat = "<8|<80|^0|^0|^0|^0|>12;"
      strPrint = "รวมเงิน|" & ConvertBathtoString(CDbl(mTotalAmount)) & "|||||" & mTotalAmount & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      .FontBold = blnFontBold
      
      strFormat = "<100|^0|^0|^0|^0|^0|^0;"
      strPrint = "หมายเหตุ||||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      strFormat = "^0|^0|^58|^0|^0|^42|^0;"
      strPrint = "||(ลงชื่อ)|||(ลงชื่อ)|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      strPrint = "||||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Not CheckNotExceedPage(mVSP, dblTextHeight) Then
         GoTo BEFORE_EXIT
      End If
   End With
   
   CheckReportHeight = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckReportHeight")
   Err.Raise gErrhandler.LastErrNo, "CheckReportHeight", gErrhandler.LastErrMsg
End Function






