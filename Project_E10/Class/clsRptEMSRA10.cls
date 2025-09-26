VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSRA10"
Private Const MODULE_NAME As String = "clsRptEMSRA10"
Private Const TITLE_NAME = "รายงานทะเบียนใบสั่งซื้อ"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<30|^50|>20" & VSP_NEW_LINE
Private Const C_HEAD_FILE_FORMAT2 As String = "<80|>20" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^12|^9|^20|^12|^21|^7|^9|^10" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "<12|^9|<20|<12|<21|>7|<9|>10" & VSP_NEW_LINE

Private Const FULL_COLUMN_FORMAT As String = "^13.5|^10|^7|^9|^5|^4|^7|^8|^10|^6|^11|^10|^6|^11" & VSP_NEW_LINE
Private Const FULL_COLUMN_DETAIL_FORMAT As String = "^6|^7.5|^10|^7|^9|^5|^4|^7|^8|^5|^5|^6|^5|^6|^5|^5|^6|^5|^6" & VSP_NEW_LINE
Private Const FULL_DETAIL_FORMAT As String = "<6|^7.5|<10|<7|<9|>5|<4|>7|<8|<5|^5|^6|^5|<6|<5|^5|>6|^5|<6" & VSP_NEW_LINE
Private Const FULL_DETAIL_FORMAT1 As String = "<6|^7.5|<10|<7|>9|>5|<4|>7|<8|<5|^5|^6|^5|<6|<5|^5|>6|^5|<6" & VSP_NEW_LINE


Private Const mstrTOT_VAT_RATE As String = "V"
Private Const mstrNON_VAT_RATE As String = "N"
Private Const mstrEXCLUDE_VAT_RATE As String = "E"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mCol() As Long
Private curY As Long
Private mCondition As String
Private mCArray As CgrdArray

Private mBudgetYear As String
Private mOrgCodeFr As String
Private mOrgCodeTo As String
Private mF128DateFr As String
Private mF128DateTo As String

Private mFlagNewOrg As Boolean
Private mCurrentRec As Long
Private mFlagLastPage As Boolean

Private mBlnPrintHeader As Boolean
Private mBlnNewPage As Boolean
Private mBlnBfooter As Boolean
Private mPWidth As Long
Private mLWidth As Long
Private mSumTotal As Double
Private mOldF128Id As String
Private mChkFull As Boolean

Private mvat As Double
Private mVAT_TYPE As String

Private Enum TCOL
   C_ORG_ID = 0
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_F128_ID
   C_F128_NO
   C_F128_DATE
   C_SUPPLIER_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_MAKE_NAME
   C_QUANTITY
   C_UNIT_SHORT_NAME
   C_UNIT_PRICE
   C_TOT_PRICE
   C_VAT_TYPE
   C_VAT_RATE

   C_COUNT
End Enum

Public Property Let P_CONDITION(pValue As String)
   mCondition = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let P_ORG_CODE_FR(pValue As String)
   mOrgCodeFr = pValue
End Property

Public Property Let P_ORG_CODE_TO(pValue As String)
   mOrgCodeTo = pValue
End Property

Public Property Let P_F128_DATE_FR(pValue As String)
   mF128DateFr = pValue
End Property

Public Property Let P_F128_DATE_TO(pValue As String)
   mF128DateTo = pValue
End Property

Public Property Let CHK_FULL(pValue As Boolean)
   mChkFull = pValue
End Property

Public Property Set SetVsp(RHS As SVSP)
   Set mVSP = RHS
   
   If Not mVSP Is Nothing Then
      mVSP.newlineSymbol = VSP_NEW_LINE
      mVSP.TableSep = VSP_TABLE_SEP
   End If
End Property

Public Property Get GetVSP() As SVSP
   Set GetVSP = mVSP
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mCArray = New CgrdArray
   Call mCArray.init(TCOL.C_COUNT)
   
   mBlnPrintHeader = True
   mBlnNewPage = True
   mBlnBfooter = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set mCArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Optional lngErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim pData() As String
Dim i As Long
Dim Rowcount As Long
Dim cls As clsPipeData

   GetData = False

   sServiceName = "E10_RepEMSRA10"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", mOrgCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", mOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_DATE_FR", mF128DateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_DATE_TO", mF128DateTo) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngErrCode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   Set cls = New clsPipeData
   ReDim pData(TCOL.C_COUNT) As String

   With cls
      Call .init(gSaSc, ColumnPipe, Rowcount, TCOL.C_COUNT, lngSout)
      Call .SetValue(TCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(TCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(TCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(TCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(TCOL.C_F128_ID, "F128_ID")
      Call .SetValue(TCOL.C_F128_NO, "F128_NO")
      Call .SetValue(TCOL.C_F128_DATE, "F128_DATE")
      Call .SetValue(TCOL.C_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(TCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(TCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(TCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(TCOL.C_VAT_TYPE, "VAT_TYPE")
      Call .SetValue(TCOL.C_VAT_RATE, "VAT_RATE")
      
      For i = 0 To Rowcount - 1
         pData(TCOL.C_ORG_ID) = .GetValue(TCOL.C_ORG_ID)
         pData(TCOL.C_ORG_CODE) = .GetValue(TCOL.C_ORG_CODE)
         pData(TCOL.C_ORG_SUBCODE) = .GetValue(TCOL.C_ORG_SUBCODE)
         pData(TCOL.C_ORG_NAME) = .GetValue(TCOL.C_ORG_NAME)
         pData(TCOL.C_F128_ID) = .GetValue(TCOL.C_F128_ID)
         pData(TCOL.C_F128_NO) = .GetValue(TCOL.C_F128_NO)
         pData(TCOL.C_F128_DATE) = .GetValue(TCOL.C_F128_DATE)
         pData(TCOL.C_SUPPLIER_NAME) = .GetValue(TCOL.C_SUPPLIER_NAME)
         pData(TCOL.C_OFFICE_MAT_CODE) = .GetValue(TCOL.C_OFFICE_MAT_CODE)
         pData(TCOL.C_OFFICE_MAT_NAME) = .GetValue(TCOL.C_OFFICE_MAT_NAME)
         pData(TCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(TCOL.C_OFFICE_MAT_MAKE_CODE)
         pData(TCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(TCOL.C_OFFICE_MAT_MAKE_NAME)
         pData(TCOL.C_QUANTITY) = .GetValue(TCOL.C_QUANTITY)
         pData(TCOL.C_UNIT_SHORT_NAME) = .GetValue(TCOL.C_UNIT_SHORT_NAME)
         pData(TCOL.C_UNIT_PRICE) = .GetValue(TCOL.C_UNIT_PRICE)
         pData(TCOL.C_TOT_PRICE) = CStr(val(pData(TCOL.C_QUANTITY)) * val(pData(TCOL.C_UNIT_PRICE)))
         pData(TCOL.C_VAT_TYPE) = .GetValue(TCOL.C_VAT_TYPE)
         pData(TCOL.C_VAT_RATE) = .GetValue(TCOL.C_VAT_RATE)

         mCArray.Add pData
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

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim sPrint As String
Dim sFormat As String

   With mVSP
      
      If .SaveFile Then
         If Not mFlagLastPage Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      Call PrintFooterGlobal(mVSP, SCREEN_ID)
      
      If .SaveFile Then
         If .CancelPrintFile Then .CancelPrintFile = False
      End If
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If

   Call PrintHeaderGlobal(mVSP, TITLE_NAME, "", "")
   Call PrintCondition
   Call PrintHeaderTable
   
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCondition()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strPrint As String
Dim strFormat As String

   With mVSP
      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      
      Call .AddTable("100|" & .newlineSymbol, "", "เงื่อนไข : " & mCondition & "|" & .newlineSymbol, mCol())
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   Err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
   Dim tbdTemp As TableBorderSettings
   Dim sTableHead As String
   Dim msizeH As Long
   Dim mfntB As String
   Dim mYY As Double
   Dim mYY2 As Double
   Dim pcol() As Long
   Dim i As Long
   
   If Not mBlnPrintHeader Then Exit Sub
   
   With mVSP
      msizeH = .FontSize
      tbdTemp = .TableBorder
      mfntB = .FontBold
      
      .TableBorder = tbAll
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER

      If mChkFull Then
         tbdTemp = mVSP.TableBorder
         mVSP.TableBorder = tbNone
         
         mYY = mVSP.currentY
         Call DrawLineHorizonSpecial(mVSP, pcol, FULL_COLUMN_FORMAT, 1, 14)
         '"               ^10           |^10                 |^15          |^5       |^10       |^10                      |^5                  |^20       |^10                             |^5       |^10" & VSP_NEW_LINE
         sTableHead = "ใบสั่งซื้อ / จ้าง| นามผู้ขาย /ผู้รับจ้าง|    หมาย    เลขวัสดุ|รายการสิ่งของ|จำนวน|หน่วยนับ|จำนวนเงิน|ประเภทเงิน| ใบส่งของผู้ขาย /ผู้รับจ้าง|  วันที่  กรรมการ|ใบส่งพัสดุ|เอกสารของผู้ขาย /ผู้จ้างขอรับเงิน| จำนวน เงิน|ส่งเบิก-จ่ายเงิน" & VSP_NEW_LINE
         Call mVSP.AddTable(FULL_COLUMN_FORMAT, "", sTableHead, pcol(), , , , , False, True)
         
         Call DrawLineHorizonSpecial(mVSP, pcol, FULL_COLUMN_FORMAT, 1, 1)
         Call DrawLineHorizonSpecial(mVSP, pcol, FULL_COLUMN_FORMAT, 9, 9)
         Call DrawLineHorizonSpecial(mVSP, pcol, FULL_COLUMN_FORMAT, 11, 12)
         Call DrawLineHorizonSpecial(mVSP, pcol, FULL_COLUMN_FORMAT, 14, 14)
         
         mYY2 = mVSP.currentY
         '                "^4|^6      ||||||^5    |^5      ||^8      |^8          |^5    |^5      ||^4    |^6
         sTableHead = "เลขที่|ลงวันที่||สำนักงาน||||||เลขที่|ลงวันที่|ตรวจรับ|ลงวันที่| นามผู้ รับของ|เลขที่|ลงวันที่||วันที่| นามผู้รับ เอกสาร" & VSP_NEW_LINE
         Call mVSP.AddTable(FULL_COLUMN_DETAIL_FORMAT, "", sTableHead, pcol(), , , , , False, True)
         
         Call DrawLineHorizonSpecial(mVSP, pcol, FULL_COLUMN_FORMAT, 1, 14)
         
         For i = 1 To 14
            Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_FORMAT, i, mVSP.currentY, mYY)
         Next i
         
         Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mYY)
         
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 1, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 2, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 10, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 11, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 13, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 14, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 15, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 16, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 18, mVSP.currentY, mYY2)
         Call DrawLineVerticalSpecial(mVSP, pcol, FULL_COLUMN_DETAIL_FORMAT, 19, mVSP.currentY, mYY2)
      
         mVSP.TableBorder = tbNone
               
      Else
      
         sTableHead = "ใบสั่งซื้อเลขที่|ลงวันที่|นามผู้ขาย/ผู้รับจ้าง|หมายเลขวัสดุสำนักงาน|รายการสิ่งของ|จำนวน|หน่วยนับ|จำนวนเงิน" & .newlineSymbol
         Call .AddTable(COLUMN_FORMAT, "", sTableHead, mCol(), , , , , False, True)
      
         .FontSize = msizeH
         .TableBorder = tbdTemp
         .FontBold = mfntB
            
      End If
      

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub

Public Function ShowData(Optional ByRef pErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Dim strPrint As String
   Dim strFormat As String
   Dim mStatus As String
   Dim NowOrgID As String
   Dim OldOrgID As String
   Dim tb As TableBorderSettings
   Dim i As Long

   ShowData = False

   If Not GetData(pErrCode) Then Exit Function

   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
   
      mPWidth = .PageWidth
      mLWidth = mPWidth - .MarginLeft - .MarginRight
      mFlagLastPage = False
      
      mSumTotal = 0
      .StartDoc
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         
         If mCArray.ItemCount > 0 Then
            For i = 1 To mCArray.ItemCount
               If mOldF128Id <> mCArray(i, TCOL.C_F128_ID) Then
                  If i <> 1 Then
                     Call PrintTotalAndVat
                     
                     mSumTotal = 0
                  End If
                  
                  strPrint = mCArray(i, TCOL.C_F128_NO) & "|"
                  strPrint = strPrint & ThaiDate(mCArray(i, TCOL.C_F128_DATE)) & "|"
                  strPrint = strPrint & mCArray(i, TCOL.C_SUPPLIER_NAME) & "|"
               Else
                  strPrint = "|||"
               End If
               strPrint = strPrint & mCArray(i, TCOL.C_OFFICE_MAT_CODE) & "|"
               strPrint = strPrint & mCArray(i, TCOL.C_OFFICE_MAT_NAME) & "|"
               strPrint = strPrint & mCArray(i, TCOL.C_QUANTITY) & "|"
               strPrint = strPrint & mCArray(i, TCOL.C_UNIT_SHORT_NAME) & "|"
               strPrint = strPrint & Format_Number(mCArray(i, TCOL.C_TOT_PRICE))

               mSumTotal = mSumTotal + val(mCArray(i, TCOL.C_TOT_PRICE))
               
               
               If mChkFull Then
                  strPrint = strPrint & "|||||||||||" & .newlineSymbol
                  Call mVSP.AddTable(FULL_DETAIL_FORMAT, "", strPrint, mCol(), , , , , , True)
               Else
                  strPrint = strPrint & .newlineSymbol
                  Call .AddTable(DETAIL_FORMAT, "", strPrint, mCol(), , , , , , True)
               End If
               
               mOldF128Id = mCArray(i, TCOL.C_F128_ID)
               mvat = mCArray(i, TCOL.C_VAT_RATE)
               mVAT_TYPE = mCArray(i, TCOL.C_VAT_TYPE)
            Next i
            
            Call PrintTotalAndVat
         End If
         mFlagLastPage = True
         
         .EndDoc
         
         Call PrintOverlayPageNo(mVSP, , 0)
      End With
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function

Private Sub PrintTotalAndVat()
On Error GoTo ErrHandle
   Dim strPrint As String
   Dim strFormat As String
   Dim amount_tot As Double
   Dim nonvat_tot As Double
   Dim vat_total As Double
   Dim mfntB As Boolean
   Dim mtbBorder As TableBorderSettings

   With mVSP
      mfntB = .FontBold
      mtbBorder = .TableBorder
      .FontBold = True
      
      If mVAT_TYPE = mstrNON_VAT_RATE Then
         mvat = 0
         amount_tot = mSumTotal
         nonvat_tot = mSumTotal
         vat_total = CDbl("0.00")
      ElseIf mVAT_TYPE = mstrTOT_VAT_RATE Then
         amount_tot = mSumTotal
         nonvat_tot = (100 * amount_tot) / (100 + mvat)
         vat_total = amount_tot - nonvat_tot
      ElseIf mVAT_TYPE = mstrEXCLUDE_VAT_RATE Then
         amount_tot = mSumTotal
         nonvat_tot = mSumTotal
         amount_tot = ((100 + mvat) * amount_tot) / 100
         vat_total = amount_tot - nonvat_tot
      End If
      
      strFormat = "<12|^9|<20|<12|>21|>7|<9|>10" & .newlineSymbol
      strPrint = "||||" & "ราคา" & "|" & _
                  "||" & Format_Number(CStr(nonvat_tot))
                     
      If mChkFull Then
         strPrint = strPrint & "||||||||||||" & .newlineSymbol
         Call mVSP.AddTable(FULL_DETAIL_FORMAT1, "", strPrint, mCol(), , , , , , True)
      Else
         strPrint = strPrint & .newlineSymbol
         Call mVSP.AddTable(strFormat, "", strPrint, mCol(), , , , , , True)
      End If
                  
      strPrint = "||||" & "ภาษี " & mvat & " %" & "|" & _
                  "||" & Format_Number(CStr(vat_total))
                  
      If mChkFull Then
         strPrint = strPrint & "||||||||||||" & .newlineSymbol
         Call mVSP.AddTable(FULL_DETAIL_FORMAT1, "", strPrint, mCol(), , , , , , True)
      Else
         strPrint = strPrint & .newlineSymbol
         Call mVSP.AddTable(strFormat, "", strPrint, mCol(), , , , , , True)
      End If
                  
      strPrint = "||||" & "รวมเงิน" & "|" & _
                  "||" & Format_Number(CStr(amount_tot))
                  
      If mChkFull Then
         strPrint = strPrint & "||||||||||||" & .newlineSymbol
         Call mVSP.AddTable(FULL_DETAIL_FORMAT1, "", strPrint, mCol(), , , , , , True)
      Else
         strPrint = strPrint & .newlineSymbol
         Call .AddTable(strFormat, "", strPrint, mCol(), , , , , , True)
      End If
                     
      .FontBold = mfntB
      .TableBorder = mtbBorder
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotalAndVat")
   Err.Raise gErrhandler.LastErrNo, "PrintTotalAndVat", gErrhandler.LastErrMsg
End Sub
