VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB08"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB08"
Private Const SCREEN_ID = "EMSSB25"
Private Const TITLE_NAME = "ใบสั่งซื้อ / ใบสั่งจ้าง"

Private Const COLUMN_FORMAT  As String = "^6|^6|^10|^50|^28" & VSP_NEW_LINE
Private Const COLUMN_FORMAT2  As String = "^6|^6|^10|^50|^13|^15" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^6|>6|<10|<50|>13|>15" & VSP_NEW_LINE

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f128_service As clsF128_DAO
Private f128_data As clsF128_DTO

Private mCArray As CgrdArray
Private mCol() As Long

Private mF128_ID As String
Private mTotalQuantity As Long
Private mHaveAttachment As Boolean
Private mSignatureHeight As Double

Private mIsPartTypeS As Boolean

Public Property Let SET_F128_ID(value As String)
   mF128_ID = value
End Property

Public Property Let SET_VSP(value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f128_service = New clsF128_DAO
   Set f128_data = New clsF128_DTO
   
   Set mCArray = New CgrdArray
   
   mCArray.init (REPEMSFB08_DETAIL.COL_COUNT)
   
   mIsPartTypeS = (gCurrAppPartType = PART_TYPE_S)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set f128_service = Nothing
   Set f128_data = Nothing
   
   Set mCArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   Call PrintSignature
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim strformat As String
   
   Dim blnFontBold As Boolean
   Dim intFontSize As Integer
   Dim tbsTableBorder As TableBorderSettings
   
   With mVSP
      
      blnFontBold = .FontBold
      intFontSize = .FontSize
      tbsTableBorder = .TableBorder
      
      Call PrintReportHeader
      Call PrintTableHeader
      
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

Public Function Preview() As Boolean
On Error GoTo ErrHandle
   
   Preview = False
   
   If Not Operate Then GoTo BEFORE_EXIT

   Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function RepEMSFB08() As Boolean
On Error GoTo ErrHandle

   RepEMSFB08 = False
   
   f128_data.SET_F128_ID = mF128_ID
   
   If Not f128_service.RepEMSFB08(f128_data) Then GoTo BEFORE_EXIT
   
   Set mCArray = f128_data.GET_F128_ARRAY_D
   
   RepEMSFB08 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB08")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB08", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   
   Dim i As Integer
   Dim dblTextHeight As Double
   Dim dblTmpY As Double
   Dim intFontSize As Integer

   Operate = False
   
   If Not RepEMSFB08() Then GoTo BEFORE_EXIT
   
   With mVSP

      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      .MarginTop = 550
      .MarginBottom = 1000
      .MarginLeft = 550
      .MarginRight = 550
      .Orientation = orPortrait
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .StartDoc (True)
      
      mSignatureHeight = CalculateSignatureHeight
      
      If Not CheckReportHeight Then
         mHaveAttachment = True
      Else
         mHaveAttachment = False
      End If
      
      Select Case mHaveAttachment
         Case True
            .TableBorder = tbAll
            
            strformat = DETAIL_FORMAT
            
            strprint = "|||ดังรายละเอียดแนบ||" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            
            .TableBorder = tbNone
            
            Call PrintDetailSummary
            Call PrintAgreement
            
            .NewPage
            
            Call PrintTableDetail
            Call PrintDetailSummary
            
         Case False
            .TableBorder = tbNone
            
            Call PrintTableDetail
            Call PrintDetailSummary
            Call PrintAgreement
            
      End Select
      
      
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
   
   Dim strprint As String
   Dim strformat As String
   Dim dblTmpY As Double
   
   With mVSP
      
      If Not mHaveAttachment Then
         strformat = "<40|^20|>40" & VSP_NEW_LINE
         strprint = "||แบบ พ.1-28" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         strprint = "||เริ่มใช้ 9 ก.พ. 41" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         
         strprint = "|กรมทางหลวง|" & VSP_NEW_LINE
         .StartTable
         Call .AddTable(strformat, "", strprint, mCol)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(16, tcFontSize, 1, 2)
         .EndTable
         
         strprint = "เลขที่  " & f128_data.GET_F128_NO & "|" & TITLE_NAME & "|หน่วยงาน  " & f128_data.GET_ORG_NAME & VSP_NEW_LINE
         .StartTable
         Call .AddTable(strformat, "", strprint, mCol)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 2)
         .EndTable
         If Not mIsPartTypeS Then
            Call DrawLineStrikeThrough_v2(5450, 750, 185, 15)
         Else
            Call DrawLineStrikeThrough_v2(4820, 450, 185, 15)
         End If
         
         strprint = "วันที่  " & ThaiLongDate(f128_data.GET_F128_DATE) & "||" & f128_data.GET_ORG_ADDR & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         
         strformat = "<35|^5|<60" & VSP_NEW_LINE
         strprint = "ถึง  " & f128_data.GET_SUPPLIER_NAME & "||ที่อยู่  " & f128_data.GET_ADDRESS & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         
         strformat = "<100|" & VSP_NEW_LINE
         strprint = "อ้างถึง "
         If Not Len(f128_data.GET_REF_DESC) = 0 Then
            strprint = strprint & " " & f128_data.GET_REF_DESC
         Else
            strprint = strprint & " " & f128_data.GET_F101_NO
         End If
         strprint = strprint & "|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)

         strformat = "^3|<52|<45" & VSP_NEW_LINE
         strprint = "|กรมทางหลวงโดย  " & f128_data.GET_AUTH_NAME & "|ตำแหน่ง  " & f128_data.GET_AUTH_POS & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         
         strformat = "<100|" & VSP_NEW_LINE
         strprint = "ตกลงซื้อ/จ้าง จากท่านซึ่งเป็นราคารวมภาษีมูลค่าเพิ่ม  ตลอดจนภาษีอากรอื่นๆ  และค่าใช้จ่ายทั้งปวงแล้ว  ตามรายการดังต่อไปนี้|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         If Not mIsPartTypeS Then
            Call DrawLineStrikeThrough_v2(630, 200, 160)
         Else
            Call DrawLineStrikeThrough_v2(415, 200, 160)
         End If
         
      Else
         strformat = "^100|" & VSP_NEW_LINE
         strprint = "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการแนบ ใบสั่งซื้อตกลงการจัดซื้อพัสดุ|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         
         strformat = "<100|" & VSP_NEW_LINE
         strprint = "เลขที่  " & f128_data.GET_F128_NO & "    ลงวันที่  " & ThaiLongDate(f128_data.GET_F128_DATE) & "|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         strprint = "ใบเบิกเลขที่  " & f128_data.GET_F20_NO & "|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableHeader()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim strformat As String
   Dim dblStartY As Double
   
   With mVSP
      
      dblStartY = .currentY
      strformat = COLUMN_FORMAT
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 5)
      .TableBorder = tbColumns
      strprint = "ลำดับ|จำนวน|หน่วยนับ|รายการ|ราคา" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      
      strformat = COLUMN_FORMAT2
      strprint = "ที่||||หน่วยละ|รวม" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 6)
      
      Call DrawLineVerticalSpecial(mVSP, mCol, strformat, 1, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strformat, 7, dblStartY, .currentY)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintTableHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableDetail()
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim i As Integer
   Dim dblStartY As Double
   Dim lngTotalQuantity As Long
   
   With mVSP
      
      .TableBorder = tbAll
      
      strformat = DETAIL_FORMAT
      For i = 1 To mCArray.ItemCount
         strprint = mCArray(i, REPEMSFB08_DETAIL.COL_ORDER_NO) & "|" _
                  & Format_Number(mCArray(i, REPEMSFB08_DETAIL.COL_QUANTITY), 0, , True) & "|" _
                  & mCArray(i, REPEMSFB08_DETAIL.COL_UNIT_NAME) & "|" _
                  & mCArray(i, REPEMSFB08_DETAIL.COL_ORDER_DETAIL) _
                  & IIf(Len(mCArray(i, REPEMSFB08_DETAIL.COL_REMARK_S)) <> 0, vbCrLf & mCArray(i, REPEMSFB08_DETAIL.COL_REMARK_S), "") & "|" _
                  & Format_Number(mCArray(i, REPEMSFB08_DETAIL.COL_PRICE), , , True) & "|" _
                  & Format_Number(mCArray(i, REPEMSFB08_DETAIL.COL_TOT_PRICE), , , True) & VSP_NEW_LINE
                        
         If mHaveAttachment And i + 1 > mCArray.ItemCount Then
            If Not CheckAttachmentHeight(strprint) Then
               .NewPage
            End If
         End If
         
         Call .AddTable_MAdj(strformat, strprint, mCol, "|0.95|0.95|0.95|0.95|0.95")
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
   
   Dim strformat As String
   Dim strprint As String
   Dim blnFontBold As Boolean
   
   With mVSP
      
      .TableBorder = tbAll
      
      strformat = "^6|>6|<10|>50|>13|>15" & VSP_NEW_LINE
      strprint = "|||รวมเป็นเงินทั้งสิ้น||" & Format_Number(f128_data.GET_TOT_AMOUNT, , , True) & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      strprint = "|||ราคาสินค้า||" & Format_Number(f128_data.GET_TOT_AMOUNT_NOVAT, , , True) & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      strprint = "|||ภาษีมูลค่าเพิ่ม  " & f128_data.GET_VAT_RATE & "  %||" & Format_Number(f128_data.GET_VAT_AMOUNT, , , True) & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      strprint = "|||รวมทั้งสิ้น  " & Format_Number(mCArray.ItemCount, 0, , True) & "  จำนวน  " & Format_Number(mTotalQuantity, 0, , True) & "  หน่วย" & Space$(10) & "รวมเป็นเงินทั้งสิ้น||" & _
                  Format_Number(f128_data.GET_TOT_AMOUNT, , , True) & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      blnFontBold = .FontBold
      .FontBold = True
      strprint = "|||(" & ConvertBathtoString(CDbl(f128_data.GET_TOT_AMOUNT)) & ")||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      .FontBold = blnFontBold
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailSummary")
   Err.Raise gErrhandler.LastErrNo, "PrintDetailSummary", gErrhandler.LastErrMsg
End Sub

Private Sub PrintAgreement()
   On Error GoTo ErrHandle
   
   Dim blnPartTypeS As Boolean
   Dim strformat As String
   Dim strprint As String
   Dim dblTmpY As Double
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then blnPartTypeS = True
   
   With mVSP
      
      strformat = "<100|^0" & VSP_NEW_LINE
      strprint = "|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      strprint = "และมีข้อตกลงเกี่ยวกับการซื้อ/การจ้าง  ไว้ต่อกันดังนี้|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(1960, 510, 160)
      Else
         Call DrawLineStrikeThrough_v2(1560, 362, 160)
      End If
      
      dblTmpY = .currentY
      .FreeLine
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(1380, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(980, 362, 160)
      End If
      .currentY = dblTmpY
      
      strprint = Space$(14) & "1. ผู้ขาย/ผู้รับจ้าง  ตกลงจะส่งมอบสิ่งของให้แก่ทางกรมทางหลวง  ณ " & f128_data.GET_CONSIGN_LOC & "|" & VSP_NEW_LINE
      Call .AddTable_MAdj(strformat, strprint, mCol, "0.95|")
      
      strprint = "ภายใน "
      If Not f128_data.GET_CONSIGN_PERIOD_TYPE = CONSIGN_PERIOD_TYPE_D Then
         strprint = strprint & f128_data.GET_CONSIGN_PERIOD & "  " & f128_data.GET_CONSIGN_PERIOD_TYPE
      Else
         strprint = strprint & CONSIGN_PERIOD_TYPE_D_DESC & " " & ThaiShortDate(f128_data.GET_CONSIGN_DATE_FR) & " - " & ThaiShortDate(f128_data.GET_CONSIGN_DATE_TO)
      End If
      strprint = strprint & "  นับตั้งแต่วันถัดจากวันรับใบสั่ง|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      strprint = Space$(14) & "2. ถ้าผู้ขาย/ผู้รับจ้าง  ไม่ส่งของหรือส่งของไม่ถูกต้องครบถ้วน  ตามรายการและหรือเวลาที่กำหนดไว้ตามใบสั่ง  กรมทางหลวงมีสิทธิบอกเลิกใบสั่งนี้ทั้งหมด|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(1550, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(1150, 362, 160)
      End If
      
      strprint = "หรือแต่บางส่วนได้และผู้ขาย/ผู้รับจ้าง ยินยอมรับผิดชอบใช้ค่าเสียหายอันเกิดจากการที่ผู้ขาย/ผู้รับจ้าง  ผิดข้อตกลงตามใบสั่งและหรือราคาที่เพิ่มขึ้นจากราคาที่กำหนด|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(1870, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(1470, 362, 160)
      End If
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(5825, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(5425, 362, 160)
      End If
      
      strprint = "ไว้ในข้อตกลงนี้  เนื่องจากการซื้อ/การจ้าง ใหม่ให้แก่กรมทางหลวงโดยสิ้นเชิง|;"
      Call .AddTable(strformat, "", strprint, mCol)
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(2150, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(1675, 440, 160)
      End If
      
      strprint = Space$(14) & "3. ในกรณีผู้ขาย/ผู้รับจ้าง  ส่งของล่วงพ้นกำหนดก็ดี  หรือกรมทางหลวงใช้สิทธิบอกเลิกใบสั่ง  เมื่อพ้นกำหนดเวลาส่งของแล้วก็ดี  ผู้ขาย/ผู้รับจ้าง  ยินยอมให้|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(1840, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(1440, 362, 160)
      End If
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(9190, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(8790, 362, 160)
      End If

      strprint = "กรมทางหลวงปรับเป็นรายวัน  ดังต่อไปนี้|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
       
      strprint = Space$(18) & "3.1 การซื้อ  ในอัตราร้อยละ  " & IIf(blnPartTypeS, "--", f128_data.GET_FINE_PERCENT) & "  ของราคาสิ่งของที่ยังไม่ได้รับมอบ|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      strprint = Space$(18) & "3.2 การจ้าง ในอัตราร้อยละ  " & IIf(blnPartTypeS, f128_data.GET_FINE_PERDAY, "--") & "  ของค่างาน/ร้อยละ  " & IIf(blnPartTypeS, f128_data.GET_FINE_PERCENT, "--") & "  ของค่างานที่ยังไม่ได้รับมอบ  แต่ต้องไม่ต่ำกว่าวันละ  100 บาท|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      strprint = "ทั้งนี้นับตั้งแต่วันถัดจากวันครบกำหนดจนถึงวันที่ผู้ขาย/ผู้รับจ้าง  ได้นำสิ่งของมาส่งให้แก่กรมทางหลวงจนถูกต้องครบถ้วนและหรือจนถึงวันที่กรมทางหลวงบอกเลิกใบสั่ง|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(3480, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(3080, 362, 160)
      End If
      
      strprint = Space$(14) & "4. ใบสั่งซื้อ/ใบสั่งจ้าง นี้ ทำขึ้นสองฉบับ  มีข้อความตรงกัน ผู้ซื้อ/ผู้ว่าจ้าง เก็บไว้ 1 ฉบับ  และผู้ขาย/ผู้รับจ้าง เก็บไว้ 1 ฉบับ|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(1550, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(975, 525, 160)
      End If
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(4780, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(4450, 300, 160)
      End If
      
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(6990, 550, 160)
      Else
         Call DrawLineStrikeThrough_v2(6590, 362, 160)
      End If
      
      strformat = "^60|^35|^5" & VSP_NEW_LINE
      strprint = "||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      strprint = "|ได้รับใบสั่งวันที่...........................................................|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintAgreement")
   Err.Raise gErrhandler.LastErrNo, "PrintAgreement", gErrhandler.LastErrMsg
End Sub

Private Sub PrintSignature()
   On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   
   With mVSP
      
      .currentY = .PageHeight - .MarginBottom - mSignatureHeight
      
      strformat = "^40|^20|^40" & VSP_NEW_LINE
      strprint = "(ลงนาม)...........................................................ผู้ซื้อ/ผู้ว่าจ้าง||(ลงนาม)...........................................................ผู้ขาย/ผู้รับจ้าง"
      Call .AddTable(strformat, "", strprint, mCol)

      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(3465, 405, 160)
      Else
         Call DrawLineStrikeThrough_v2(3100, 325, 160)
      End If
      If Not mIsPartTypeS Then
         Call DrawLineStrikeThrough_v2(9990, 520, 160)
      Else
         Call DrawLineStrikeThrough_v2(9520, 405, 160)
      End If
      
      strprint = "( " & f128_data.GET_AUTH_NAME & " )||(...........................................................)" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      strprint = f128_data.GET_AUTH_POS & "||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignature")
   Err.Raise gErrhandler.LastErrNo, "PrintSignature", gErrhandler.LastErrMsg
End Sub

Private Function CheckReportHeight() As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim i As Integer
   Dim dblTextHeight As Double
   Dim blnFontBold As Boolean
   
   CheckReportHeight = False
   
   With mVSP
   
      dblTextHeight = 0
      mTotalQuantity = 0
      
      strformat = DETAIL_FORMAT
      
      ' รายการซื้อ/จ้าง
      
      For i = 1 To mCArray.ItemCount
         strprint = mCArray(i, REPEMSFB08_DETAIL.COL_ORDER_NO) & "|" _
                  & mCArray(i, REPEMSFB08_DETAIL.COL_QUANTITY) & "|" _
                  & mCArray(i, REPEMSFB08_DETAIL.COL_UNIT_NAME) & "|" _
                  & mCArray(i, REPEMSFB08_DETAIL.COL_ORDER_DETAIL) & "|" _
                  & mCArray(i, REPEMSFB08_DETAIL.COL_PRICE) & "|" _
                  & mCArray(i, REPEMSFB08_DETAIL.COL_TOT_PRICE) & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
         mTotalQuantity = mTotalQuantity + CLng(mCArray(i, REPEMSFB08_DETAIL.COL_QUANTITY))
      Next i
      
      strformat = "^6|>6|<8|>56|>11|>13" & VSP_NEW_LINE
      strprint = "|||รวมเป็นเงินทั้งสิ้น||" & Format_Number(f128_data.GET_TOT_AMOUNT, , , True) & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "|||ราคาสินค้า||" & Format_Number(f128_data.GET_TOT_AMOUNT_NOVAT, , , True) & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "|||ภาษีมูลค่าเพิ่ม  " & f128_data.GET_VAT_RATE & "  %||" & Format_Number(f128_data.GET_VAT_AMOUNT, , , True) & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "|||รวมทั้งสิ้น  " & Trim$(CStr(mCArray.ItemCount)) & "  จำนวน  " & _
                  Format_Number(mTotalQuantity, 0, , True) & "  หน่วย" & Space$(10) & _
                  "รวมเป็นเงินทั้งสิ้น||" & Format_Number(f128_data.GET_TOT_AMOUNT, , , True) & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      blnFontBold = .FontBold
      .FontBold = True
      
      strprint = "|||(" & ConvertBathtoString(CDbl(f128_data.GET_TOT_AMOUNT)) & ")||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      .FontBold = blnFontBold
      
      
      ' ข้อตกลงการซื้อ/จ้าง
      strformat = "<100|^0" & VSP_NEW_LINE
      
      strprint = "|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "และมีข้อตกลงเกี่ยวกับการซื้อ/การจ้าง  ไว้ต่อกันดังนี้|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(14) & "1. ผู้ขาย/ผู้รับจ้าง  ตกลงจะส่งมอบสิ่งของให้แก่ทางกรมทางหลวง  ณ " & f128_data.GET_CONSIGN_LOC & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "ภายใน  " & f128_data.GET_CONSIGN_PERIOD & "  " & f128_data.GET_CONSIGN_PERIOD_TYPE & "  นับตั้งแต่วันถัดจากวันรับใบสั่ง|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(14) & "2. ถ้าผู้ขาย/ผู้รับจ้าง  ไม่ส่งของหรือส่งของไม่ถูกต้องครบถ้วน  ตามรายการและหรือเวลาที่กำหนดไว้ตามใบสั่ง  กรมทางหลวงมีสิทธิบอกเลิกใบสั่งนี้ทั้งหมด|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "หรือแต่บางส่วนได้และผู้ขาย/ผู้รับจ้าง ยินยอมรับผิดชอบใช้ค่าเสียหายอันเกิดจากการที่ผู้ขาย/ผู้รับจ้าง  ผิดข้อตกลงตามใบสั่งและหรือราคาที่เพิ่มขึ้นจากราคาที่กำหนด|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "ไว้ในข้อตกลงนี้  เนื่องจากการซื้อ/การจ้าง ใหม่ให้แก่กรมทางหลวงโดยสิ้นเชิง|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(14) & "3. ในกรณีผู้ขาย/ผู้รับจ้าง  ส่งของล่วงพ้นกำหนดก็ดี  หรือกรมทางหลวงใช้สิทธิบอกเลิกใบสั่ง  เมื่อพ้นกำหนดเวลาส่งของแล้วก็ดี  ผู้ขาย/ผู้รับจ้าง  ยินยอมให้|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "กรมทางหลวงปรับเป็นรายวัน  ดังต่อไปนี้|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)

      strprint = Space$(18) & "3.1 การซื้อ  ในอัตราร้อยละ  " & f128_data.GET_FINE_PERCENT & "  ของราคาสิ่งของที่ยังไม่ได้รับมอบ|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(18) & "3.2 การจ้าง ในอัตราวันละ  --  บาทของค่างาน/ร้อยละ  --  ของค่างานที่ยังไม่ได้รับมอบ  แต่ต้องไม่ต่ำกว่าวันละ  100 บาท|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)

      strprint = "ทั้งนี้นับตั้งแต่วันถัดจากวันครบกำหนดจนถึงวันที่ผู้ขาย/ผู้รับจ้าง  ได้นำสิ่งของมาส่งให้แก่กรมทางหลวงจนถูกต้องครบถ้วนและหรือจนถึงวันที่กรมทางหลวงบอกเลิกใบสั่ง|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(14) & "4. ใบสั่งซื้อ/ใบสั่งจ้าง นี้ ทำขึ้นสองฉบับ  มีข้อความตรงกัน ผู้ซื้อ/ผู้ว่าจ้าง เก็บไว้ 1 ฉบับ  และผู้ขาย/ผู้รับจ้าง เก็บไว้ 1 ฉบับ|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strformat = "^60|^35|^5" & VSP_NEW_LINE
      strprint = "|||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "|ได้รับใบสั่งวันที่...........................................................|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "|||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      ' ลงนามส่วนท้าย
      dblTextHeight = dblTextHeight + mSignatureHeight
      
      If Not CheckNotExceedPage(mVSP, dblTextHeight) Then
         GoTo BEFORE_EXIT
      End If
   End With
   
   CheckReportHeight = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateText")
   Err.Raise gErrhandler.LastErrNo, "CalculateText", gErrhandler.LastErrMsg
End Function

Private Function CheckAttachmentHeight(pPrint As String) As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim blnFontBold As Boolean
   Dim dblTextHeight As Double
   
   CheckAttachmentHeight = False
   
   With mVSP
      
      dblTextHeight = 0
      
      strformat = DETAIL_FORMAT
      strprint = pPrint
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strformat = "^6|>6|<8|>56|>11|>13" & VSP_NEW_LINE
      strprint = "|||รวมเป็นเงินทั้งสิ้น||" & Format_Number(f128_data.GET_TOT_AMOUNT, , , True) & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      strprint = "|||ราคาสินค้า||" & Format_Number(f128_data.GET_VAT_AMOUNT, , , True) & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      strprint = "|||ภาษีมูลค่าเพิ่ม  " & f128_data.GET_VAT_RATE & "  %||" & Format_Number(f128_data.GET_VAT_AMOUNT, , , True) & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      strprint = "|||รวมทั้งสิ้น  " & Trim$(CStr(mCArray.ItemCount)) & "  จำนวน  " & _
                  Format_Number(mTotalQuantity, 0, , True) & "  หน่วย" & Space$(10) & "รวมเป็นเงินทั้งสิ้น||" & _
                  Format_Number(f128_data.GET_TOT_AMOUNT, , , True) & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      blnFontBold = .FontBold
      .FontBold = True
      strprint = "|||(" & ConvertBathtoString(CDbl(f128_data.GET_TOT_AMOUNT)) & ")||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      .FontBold = blnFontBold
      
      strprint = "|||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      dblTextHeight = dblTextHeight + mSignatureHeight
      
      If Not CheckNotExceedPage(mVSP, dblTextHeight) Then
         GoTo BEFORE_EXIT
      End If
   End With
   
   CheckAttachmentHeight = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckAttachmentHeight")
   Err.Raise gErrhandler.LastErrNo, "CheckAttachmentHeight", gErrhandler.LastErrMsg
End Function

Private Function CalculateSignatureHeight() As Double
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim dblTextHeight As Double
   
   dblTextHeight = 0
   
   strformat = "^40|^20|^40" & VSP_NEW_LINE
   strprint = "(ลงนาม)...........................................................ผู้ซื้อ/ผู้ว่าจ้าง||(ลงนาม)...........................................................ผู้ขาย/ผู้รับจ้าง"
   Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
   
   strprint = "( " & f128_data.GET_AUTH_NAME & " )||(...........................................................)" & VSP_NEW_LINE
   Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
   
   strprint = f128_data.GET_AUTH_POS & "||" & VSP_NEW_LINE
   Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
   
   CalculateSignatureHeight = dblTextHeight
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateSignatureHeight")
   Err.Raise gErrhandler.LastErrNo, "CalculateSignatureHeight", gErrhandler.LastErrMsg
End Function

Private Sub DrawLineStrikeThrough_v2(ByVal dStart As Double, ByVal dWidth As Double, ByVal adjY As Double, Optional ByVal pPenWidth As Integer = 0)
On Error GoTo ErrHandle

   Dim TpenWidth As Integer
   Dim retString() As String
   With mVSP
      
      TpenWidth = .PenWidth
      .PenWidth = IIf(pPenWidth = 0, 10, pPenWidth)
      
      Call .DrawLine((.MarginLeft + dStart), .currentY - adjY, (.MarginLeft + dStart + dWidth), .currentY - adjY)
      
      .PenWidth = TpenWidth
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineStrikeThrough_v2")
   Err.Raise gErrhandler.LastErrNo, "DrawLineStrikeThrough_v2", gErrhandler.LastErrMsg
End Sub

Private Sub DrawLineStrikethrough(x1_1 As Double, x1_2 As Double, x2_1 As Double, x2_2 As Double, adjustY As Double)
On Error GoTo ErrHandle
   
   Dim intPenWidth As Integer
   
   With mVSP
      
      intPenWidth = .PenWidth
      .PenWidth = 10
            
      Call .DrawLine(.MarginLeft + x1_1, .currentY - adjustY, .MarginLeft + x1_2, .currentY - adjustY)

      .PenWidth = intPenWidth
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineStrikethrough")
   Err.Raise gErrhandler.LastErrNo, "DrawLineStrikethrough", gErrhandler.LastErrMsg
End Sub


