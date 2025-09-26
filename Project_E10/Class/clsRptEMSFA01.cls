VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSFA01"
Private Const MODULE_NAME As String = "clsRptEMSFA01"

Private Const CONST_CONDITION_FORMAT As String = "<7|<78|<15;"

Private Enum DrawMultiLineDirection
   dldUp = 0
   dldDown = 1
End Enum

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mcol() As Long
Private curY As Long
Private mCondition As String
Private mcArray As CgrdArray
Private mCArrayP As CgrdArray

Private Const CONST_ADJ_Y As Double = 100

Private mF102_ID As String

Private mOrgID As String
Private mF102No As String
Private mF102Date As String
Private mBudgetYear As String
Private mFlagRequest As String
Private mSectionName As String
Private mSectionFrom As String
Private mSectionTo As String
Private mRemark As String
Private mSTATUS As String
Private mRequestName As String
Private mRequestPos As String
Private mRequestDate As String
Private mFlagApproval As String
Private mApprName As String
Private mApprPos As String
Private mApprDate As String
Private mPayApprName As String
Private mPayApprDate As String
Private mPayDate As String
Private mPayDesc As String
Private mAccountDate As String
Private mAccountDesc As String
Private mReceiveDate As String
Private mReceiveDetail As String
Private mReceiveName As String
Private mReceivePos As String
Private mFlagPartialRec As String
Private mPurchaseDesc As String
Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String

Private mRecordCount As Long
Private mTotalItem As Long
Private mTotalPrice As Double
Private mPrintEmpty As String

Private Enum TCOL
   C_OFFICE_MAT_ID = 0
   C_ORDER_NO
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_TYPE_NAME
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_UNIT_NAME
   C_QUANTITY

   C_COUNT
End Enum

Private Enum TCOL_P
   C_OFFICE_MAT_ID_P = 0
   C_OFFICE_MAT_CODE_P
   C_OFFICE_MAT_NAME_P
   C_OFFICE_MAT_TYPE_ID_P
   C_OFFICE_MAT_TYPE_CODE_P
   C_OFFICE_MAT_TYPE_NAME_P
   C_UNIT_ID_P
   C_UNIT_CODE_P
   C_UNIT_SHORT_NAME_P
   C_UNIT_NAME_P
   C_QUANTITY_P
   C_QUANTITY_STOCK_P
   C_QUANTITY_PURCHASE_P
   C_UNIT_PRICE_P
   C_PAY_DATE_P

   C_COUNT
End Enum

Public Property Let P_F102_ID(pValue As String)
   mF102_ID = pValue
End Property

Public Property Set SetVsp(RHS As SVSP)
   Set mVSP = RHS
End Property

Public Property Get GetVSP() As SVSP
   Set GetVSP = mVSP
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mcArray = New CgrdArray
   Set mCArrayP = New CgrdArray
   
   Call mcArray.init(TCOL.C_COUNT)
   Call mCArrayP.init(TCOL_P.C_COUNT)
   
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

Private Function GetData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim pData() As String
Dim i As Long
Dim Rowcount As Long
Dim cls As clsPipeData

GetData = False

   sServiceName = "E10_GetF102"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "C") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F102_ID", mF102_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   mF102_ID = SASDGetValue(gSaSc, lngSout, "F102_ID")
   mOrgID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mF102No = SASDGetValue(gSaSc, lngSout, "F102_NO")
   mF102Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F102_DATE"))
   mBudgetYear = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mFlagRequest = SASDGetValue(gSaSc, lngSout, "FLAG_REQUEST")
   mSectionName = SASDGetValue(gSaSc, lngSout, "SECTION_NAME")
   mSectionFrom = SASDGetValue(gSaSc, lngSout, "SECTION_FROM")
   mSectionTo = SASDGetValue(gSaSc, lngSout, "SECTION_TO")
   mRemark = SASDGetValue(gSaSc, lngSout, "REMARK")
   mSTATUS = SASDGetValue(gSaSc, lngSout, "STATUS")
   mRequestName = SASDGetValue(gSaSc, lngSout, "REQUEST_NAME")
   mRequestPos = SASDGetValue(gSaSc, lngSout, "REQUEST_POS")
   mRequestDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "REQUEST_DATE"))
   mFlagApproval = SASDGetValue(gSaSc, lngSout, "FLAG_APPROVAL")
   mApprName = SASDGetValue(gSaSc, lngSout, "APPR_NAME")
   mApprPos = SASDGetValue(gSaSc, lngSout, "APPR_POS")
   mApprDate = ThaiShortDateShortYear(SASDGetValue(gSaSc, lngSout, "APPR_DATE"))
   mPayApprName = SASDGetValue(gSaSc, lngSout, "PAY_APPR_NAME")
   mPayApprDate = ThaiShortDateShortYear(SASDGetValue(gSaSc, lngSout, "PAY_APPR_DATE"))
   mPayDate = ThaiShortDateShortYear(SASDGetValue(gSaSc, lngSout, "PAY_DATE"))
   mPayDesc = SASDGetValue(gSaSc, lngSout, "PAY_DESC")
   mAccountDate = ThaiShortDateShortYear(SASDGetValue(gSaSc, lngSout, "ACCOUNT_DATE"))
   mAccountDesc = SASDGetValue(gSaSc, lngSout, "ACCOUNT_DESC")
   mReceiveDate = ThaiShortDateShortYear(SASDGetValue(gSaSc, lngSout, "RECEIVE_DATE"))
   mReceiveDetail = SASDGetValue(gSaSc, lngSout, "RECEIVE_DETAIL")
   mReceiveName = SASDGetValue(gSaSc, lngSout, "RECEIVE_NAME")
   mReceivePos = SASDGetValue(gSaSc, lngSout, "RECEIVE_POS")
   mFlagPartialRec = SASDGetValue(gSaSc, lngSout, "FLAG_PARTIAL_REC")
   mPurchaseDesc = SASDGetValue(gSaSc, lngSout, "PURCHASE_DESC")
   mCreateUser = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   mCreateDatetime = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   mUpdateUser = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   mUpdateDatetime = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))

   '/* REQUEST PART */

   Set cls = New clsPipeData
   ReDim pData(TCOL.C_COUNT) As String

   With cls
   
      Call .init(gSaSc, ColumnPipe, Rowcount, TCOL.C_COUNT, lngSout)
      
      Call .SetValue(TCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(TCOL.C_ORDER_NO, "ORDER_NO")
      Call .SetValue(TCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(TCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(TCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(TCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(TCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(TCOL.C_QUANTITY, "QUANTITY")
      
      For i = 0 To Rowcount - 1
      
         pData(TCOL.C_OFFICE_MAT_ID) = .GetValue(TCOL.C_OFFICE_MAT_ID)
         pData(TCOL.C_ORDER_NO) = .GetValue(TCOL.C_ORDER_NO)
         pData(TCOL.C_OFFICE_MAT_CODE) = .GetValue(TCOL.C_OFFICE_MAT_CODE)
         pData(TCOL.C_OFFICE_MAT_NAME) = .GetValue(TCOL.C_OFFICE_MAT_NAME)
         pData(TCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_ID)
         pData(TCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(TCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(TCOL.C_UNIT_ID) = .GetValue(TCOL.C_UNIT_ID)
         pData(TCOL.C_UNIT_CODE) = .GetValue(TCOL.C_UNIT_CODE)
         pData(TCOL.C_UNIT_SHORT_NAME) = .GetValue(TCOL.C_UNIT_SHORT_NAME)
         pData(TCOL.C_UNIT_NAME) = .GetValue(TCOL.C_UNIT_NAME)
         pData(TCOL.C_QUANTITY) = .GetValue(TCOL.C_QUANTITY)
         
         mcArray.Add pData
      Next i
      
   End With
   
   '/* PAY PART */
      
   Rowcount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT_P"))
   Set cls = New clsPipeData
   ReDim pData(TCOL_P.C_COUNT) As String
   
   If Rowcount > 0 Then

      With cls
      
         Call .init(gSaSc, ColumnPipe, Rowcount, TCOL_P.C_COUNT, lngSout)
   
         Call .SetValue(TCOL_P.C_OFFICE_MAT_ID_P, "OFFICE_MAT_ID_P")
         Call .SetValue(TCOL_P.C_OFFICE_MAT_CODE_P, "OFFICE_MAT_CODE_P")
         Call .SetValue(TCOL_P.C_OFFICE_MAT_NAME_P, "OFFICE_MAT_NAME_P")
         Call .SetValue(TCOL_P.C_OFFICE_MAT_TYPE_ID_P, "OFFICE_MAT_TYPE_ID_P")
         Call .SetValue(TCOL_P.C_OFFICE_MAT_TYPE_CODE_P, "OFFICE_MAT_TYPE_CODE_P")
         Call .SetValue(TCOL_P.C_OFFICE_MAT_TYPE_NAME_P, "OFFICE_MAT_TYPE_NAME_P")
         Call .SetValue(TCOL_P.C_UNIT_ID_P, "UNIT_ID_P")
         Call .SetValue(TCOL_P.C_UNIT_CODE_P, "UNIT_CODE_P")
         Call .SetValue(TCOL_P.C_UNIT_SHORT_NAME_P, "UNIT_SHORT_NAME_P")
         Call .SetValue(TCOL_P.C_UNIT_NAME_P, "UNIT_NAME_P")
         Call .SetValue(TCOL_P.C_QUANTITY_P, "QUANTITY_P")
         Call .SetValue(TCOL_P.C_QUANTITY_STOCK_P, "QUANTITY_STOCK_P")
         Call .SetValue(TCOL_P.C_UNIT_PRICE_P, "UNIT_PRICE_P")
         Call .SetValue(TCOL_P.C_QUANTITY_PURCHASE_P, "QUANTITY_PURCHASE_P")
            
         For i = 0 To Rowcount - 1
            
            pData(TCOL_P.C_OFFICE_MAT_ID_P) = .GetValue(TCOL_P.C_OFFICE_MAT_ID_P)
            pData(TCOL_P.C_OFFICE_MAT_CODE_P) = .GetValue(TCOL_P.C_OFFICE_MAT_CODE_P)
            pData(TCOL_P.C_OFFICE_MAT_NAME_P) = .GetValue(TCOL_P.C_OFFICE_MAT_NAME_P)
            pData(TCOL_P.C_OFFICE_MAT_TYPE_ID_P) = .GetValue(TCOL_P.C_OFFICE_MAT_TYPE_ID_P)
            pData(TCOL_P.C_OFFICE_MAT_TYPE_CODE_P) = .GetValue(TCOL_P.C_OFFICE_MAT_TYPE_CODE_P)
            pData(TCOL_P.C_OFFICE_MAT_TYPE_NAME_P) = .GetValue(TCOL_P.C_OFFICE_MAT_TYPE_NAME_P)
            pData(TCOL_P.C_UNIT_ID_P) = .GetValue(TCOL_P.C_UNIT_ID_P)
            pData(TCOL_P.C_UNIT_CODE_P) = .GetValue(TCOL_P.C_UNIT_CODE_P)
            pData(TCOL_P.C_UNIT_SHORT_NAME_P) = .GetValue(TCOL_P.C_UNIT_SHORT_NAME_P)
            pData(TCOL_P.C_UNIT_NAME_P) = .GetValue(TCOL_P.C_UNIT_NAME_P)
            pData(TCOL_P.C_QUANTITY_P) = .GetValue(TCOL_P.C_QUANTITY_P)
            pData(TCOL_P.C_QUANTITY_STOCK_P) = Format_Number(.GetValue(TCOL_P.C_QUANTITY_STOCK_P), 0)
            pData(TCOL_P.C_QUANTITY_PURCHASE_P) = Format_Number(.GetValue(TCOL_P.C_QUANTITY_PURCHASE_P), 0)
            pData(TCOL_P.C_UNIT_PRICE_P) = .GetValue(TCOL_P.C_UNIT_PRICE_P)
            pData(TCOL_P.C_PAY_DATE_P) = .GetValue(TCOL_P.C_PAY_DATE_P)
   
            mCArrayP.Add pData
      
         Next i
         
      End With
   End If
   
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
      
'      Call PrintFooterGlobal(mvsp, SCREEN_ID)
      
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

   Call PrintHeader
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

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strprint As String
Dim strformat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      
      .StartTable
         
         strformat = "<12|^76|>12;"
         strprint = "|ใบเบิก - จ่ายพัสดุ|พ. 1-02" & vbCrLf & "กรมทางหลวง" & vbCrLf & "เริ่มใช้ 1  ก.ย. 16"
         
         Call .AddTable(strformat, "", strprint, mcol())
         
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 2, 1, 2)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2, 1, 2)

      .EndTable
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub DrawMultiLineHorizontal(pSVSP As SVSP, pCol() As Long, pformat As String, pPrint As String, _
                                    pStartCol As Long, pEndCol As Long, _
                                    Optional pDirection As DrawMultiLineDirection = dldDown, _
                                    Optional pAdjFormat As String = "")
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim ps As Long
Dim cy As Double

Dim RowHeigth As Double, MultiRowHeigth As Double
Dim i As Long, Direction As Long, AdjustedY As Long

   With pSVSP
   
      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      ps = .penStyle

      cy = .currentY

      Call CalTable(pSVSP, pCol(), pformat, pformat, RowHeigth, pAdjFormat)
      Call CalTable(pSVSP, pCol(), pformat, pPrint, MultiRowHeigth, pAdjFormat)
      
      If pDirection = dldUp Then Direction = RowHeigth * -1: AdjustedY = CONST_ADJ_Y * -1 Else Direction = RowHeigth: AdjustedY = CONST_ADJ_Y
      
      .currentY = .currentY - CONST_ADJ_Y
      
      For i = 1 To (MultiRowHeigth / RowHeigth)
         Call DrawLineHorizonSpecial(pSVSP, mcol(), pformat, pStartCol, pEndCol)
         .currentY = .currentY + Direction
      Next i
      
      .penStyle = ps
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
      
      .currentY = cy
   
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawMultiLineHorizontal")
   Err.Raise gErrhandler.LastErrNo, "DrawMultiLineHorizontal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCondition()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim cy As Double, Cy2 As Double
Dim ps As PenStyleSettings
Dim calRow As Double, calMultiRow As Double
Dim strprint As String
Dim strformat As String, strFormat2 As String, strFormat3 As String
Dim strAdjFormat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      ps = .penStyle
      
      .TableBorder = tbNone
      .FontSize = 14
      .FontBold = False
      .penStyle = psDot
      
      strformat = "<6|<50|<10|<9|<26;"
      strFormat2 = "<6|<50|<10|<9|<26;"
      
      Call CalTable(mVSP, mcol(), "<100|;", "|", calRow)
      
      cy = .currentY
      
      strprint = "||||"
      Call .AddTable_MAdj(strformat, strprint, mcol(), "")
      
      strAdjFormat = "|0.90|||"
      strprint = "จาก|" & mSectionFrom & "|||"
      Call .AddTable_MAdj(strFormat2, strprint, mcol(), strAdjFormat)
      Call DrawMultiLineHorizontal(mVSP, mcol(), strformat, strprint, 2, 2, dldUp, strAdjFormat)
      
      strprint = "ถึง|" & mSectionTo & "|||"
      Call .AddTable_MAdj(strFormat2, strprint, mcol(), strAdjFormat)
      Call DrawMultiLineHorizontal(mVSP, mcol(), strformat, strprint, 2, 2, dldUp, strAdjFormat)
      
      Cy2 = .currentY
      .currentY = cy
      
      strprint = "|||เลขที่|" & mF102No & ""
      Call .AddTable_MAdj(strformat, strprint, mcol(), "")
      Call DrawMultiLineHorizontal(mVSP, mcol(), strFormat2, strprint, 5, 5, dldUp)
      
      strprint = "|||วันที่|" & mF102Date & ""
      Call .AddTable_MAdj(strFormat2, strprint, mcol(), "")
      Call DrawMultiLineHorizontal(mVSP, mcol(), strFormat2, strprint, 5, 5, dldUp)
      
      strAdjFormat = "||||0.90"
      strprint = "|||หน่วยงาน|" & mSectionName & ""
      Call .AddTable_MAdj(strFormat2, strprint, mcol(), strAdjFormat)
      Call DrawMultiLineHorizontal(mVSP, mcol(), strFormat2, strprint, 5, 5, dldUp, strAdjFormat)
      
      .currentY = IIf(Cy2 > .currentY, Cy2, .currentY) 'max(cy2, .currentY)
      
      .penStyle = ps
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
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strformat As String
Dim strprint As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 12
      .FontBold = False
   
      .StartTable

         strformat = "^7|^29|^7|^9|^9|^13|^13|^12;"
         
         strprint = "ลำดับที่|รายการ|หน่วยนับ|จำนวน||ราคา||ใช้งาน"
         Call .AddTable(strformat, "", strprint, mcol())
         
         strprint = "|||เบิก|จ่าย|หน่วย|รวม|"
         Call .AddTable(strformat, "", strprint, mcol())
         
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
         Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
         Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
         
         Call .TableCell(2, tcColSpan, 1, 4, 1, 5)
         Call .TableCell(2, tcColSpan, 1, 6, 1, 7)
         
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 8)
         
      .EndTable
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTotal(TotalItem As Long, TotalQuantity As Long, Optional RunMode As Boolean = True, Optional ByRef ColHeigth As Double)
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strformat As String
Dim strprint As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 12
      .FontBold = False
   
      .StartTable
         ColHeigth = 0
         strformat = "^7|<29|<7|>9|>9|>13|>13|<12;"
         strprint = "|" & "รวม" & ConvertNumtoString(CDbl(TotalItem)) & "รายการ จำนวน" & ConvertNumtoString(CDbl(TotalQuantity)) & "หน่วย" & "||||||"
         
         If RunMode Then
            Call .AddTable(strformat, "", strprint, mcol())
         Else
            Call CalTable(mVSP, mcol(), strformat, strprint, ColHeigth)
         End If
   
      .EndTable
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub PrintSign(ItemCount As Long, Optional ByVal isCalHeight As Boolean, Optional ByRef pHeight As Double)
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strformat As String
Dim strprint As String

Dim mStartYFooter As Double
Dim mHeightFooter As Double
   
   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      
      If Not isCalHeight Then
         '' Sign Info always on bottom
         Call PrintSign(ItemCount, True, mHeightFooter)
         .currentY = .PageHeightBeforeNewPage - mHeightFooter
      End If
      
      strformat = "<100|0;"
      strprint = "|;"
      Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
      
      mStartYFooter = .currentY
      If Not isCalHeight Then
         Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      End If
      
      strformat = "<10|^35|^!5|<10|^35|^5;"
      strprint = "ผู้เบิก|||จ่ายเมื่อ| " & mPayDate & "|;"
      Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
      
      If GetLenght(mRequestName) <> 0 Then
         strformat = ">10|^35|<!5|>10|^35|^5;"
         strprint = "|( " & mRequestName & " )||คลังพัสดุ||;"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      Else
         strformat = ">10|^35|<!5|>10|^35|^5;"
         strprint = "(||)|คลังพัสดุ||;"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      End If
      
      If GetLenght(mPayDesc) <> 0 Then
         strformat = ">10|^35|^!5|>10|^35|<5;"
         strprint = "ตำแหน่ง|" & mRequestPos & "|||( " & mPayDesc & " )|;"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      Else
         strformat = ">10|^35|^!5|>10|^35|<5;"
         strprint = "ตำแหน่ง|" & mRequestPos & "||(||);"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      End If
      
      If Not isCalHeight Then
         .penStyle = psDot
         Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
         .penStyle = psSolid
      End If
      
      strformat = "<10|^35|^!5|<12|^33|^5;"
      strprint = "ผู้อนุมัติให้เบิก|||ลงบัญชีพัสดุเมื่อ| " & mAccountDate & "|;"
      Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
      
      If GetLenght(mApprName) <> 0 Then
         strformat = ">10|^35|<!5|>10|^35|^5;"
         strprint = "|( " & mApprName & " )||บัญชีพัสดุ||;"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      Else
         strformat = ">10|^35|<!5|>10|^35|^5;"
         strprint = "(||)|บัญชีพัสดุ||;"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      End If
      
      If GetLenght(mAccountDesc) <> 0 Then
         strformat = ">10|^35|^!5|>10|^35|<5;"
         strprint = "ตำแหน่ง|" & mApprPos & "|||( " & mAccountDesc & " )|;"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      Else
         strformat = ">10|^35|^!5|>10|^35|<5;"
         strprint = "ตำแหน่ง|" & mApprPos & "||(||);"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      End If
      
      strformat = ">10|^35|^!5|^50;"
      strprint = "|" & mApprDate & "||;"
      Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
      
      If Not isCalHeight Then
         .penStyle = psDot
         Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
         .penStyle = psSolid
      End If
      
''      strFormat = "<10|^35|^!5|<9|^10|>7|^4|<7|<13;"
''      strPrint = "จ่ายได้|||รับของเมื่อ| " & mReceiveDate & "|จำนวน|" & ItemCount & "|รายการ|" & mReceiveDetail & ";"
      strformat = "<10|^35|^!5|<9|<10|^7|<24;"
      strprint = "จ่ายได้|||รับของเมื่อ| " & mReceiveDate & "|รายการ|" & mReceiveDetail & ";"
      Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
      
      strformat = ">10|^35|^!5|>10|^35|^5;"
      strprint = "หัวหน้าพัสดุ|||ผู้รับของ||;"
      Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
      
      If GetLenght(mPayApprName) <> 0 And GetLenght(mReceiveName) <> 0 Then
         strformat = ">10|^35|<!5|>10|^35|<5;"
         strprint = "|( " & mPayApprName & " )|||( " & mReceiveName & " )|;"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      ElseIf GetLenght(mPayApprName) <> 0 And GetLenght(mReceiveName) = 0 Then
         strformat = ">10|^35|<!5|>10|^35|<5;"
         strprint = "|( " & mPayApprName & " )||(||);"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      ElseIf GetLenght(mPayApprName) = 0 And GetLenght(mReceiveName) <> 0 Then
         strformat = ">10|^35|<!5|>10|^35|<5;"
         strprint = "(||)||( " & mReceiveName & " )|;"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      Else
         strformat = ">10|^35|<!5|>10|^35|<5;"
         strprint = "(||)|(||);"
         Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
         
      End If
      
      strprint = "|" & mPayApprDate & "||ตำแหน่ง| " & mReceivePos & "|;"
      Call PrintWithOption(isCalHeight, strformat, strprint, pHeight)
      
      If Not isCalHeight Then
         Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
         Call .DrawLine(.MarginLeft, mStartYFooter, .MarginLeft, .currentY)
         Call .DrawLine(.PageWidth - .MarginRight, mStartYFooter, .PageWidth - .MarginRight, .currentY)
      End If
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignZone")
   Err.Raise gErrhandler.LastErrNo, "PrintSignZone", gErrhandler.LastErrMsg
End Sub

Private Function CalEndPart() As Double
On Error GoTo ErrHandle
Dim cal As Double
CalEndPart = 0

   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   Call CalTable(mVSP, mcol(), "<100|;", "|", cal)
   
CalEndPart = cal
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalEndPart")
   Err.Raise gErrhandler.LastErrNo, "CalEndPart", gErrhandler.LastErrMsg
End Function

Public Function CountItem(marr As CgrdArray, pCol As Long, pData As String)
On Error GoTo ErrHandle
Dim i As Long
Dim FoundItem As Long

   For i = 1 To marr.ItemCount
      If marr(i, pCol) = pData Then
         FoundItem = FoundItem + 1
      End If
   Next i
   
CountItem = FoundItem

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CountItem")
   Err.Raise gErrhandler.LastErrNo, "CountItem", gErrhandler.LastErrMsg
End Function

Private Function ChkNewPage_EX(ByVal Format As String, Body As String, colsize() As Long) As Boolean
On Error GoTo ErrHandle
   Dim lRowHel As Double
   lRowHel = 0
Dim CalLine As Double

   With mVSP
   
      Call CalTable(mVSP, mcol(), Format, Body, CalLine)
      If (.currentY + CalLine) > (.PageHeight + .MarginBottom) Then
         GoTo BEFORE_EXIT
      End If
 
   End With

   ChkNewPage_EX = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkNewPage")
   Err.Raise gErrhandler.LastErrNo, "ChkNewPage", gErrhandler.LastErrMsg
End Function

Private Sub PrintRemark(cy As Double)
On Error GoTo ErrHandle

   Exit Sub 'don't do anything 20120123

Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim CyEnd As Double
Dim i As Long
Dim CutTextLength As Long
Dim strformat As String
Dim strprint As String
Dim sTempRemark As String
Dim CalTableHei As Double
Dim CalRowHei As Double
Dim bRemarkCut As Boolean
Dim mStartYFooter As Double

Dim retData() As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      CyEnd = .currentY

      .currentY = cy
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      
      strformat = "^7|<29|<7|>9|>9|>13|>13|<12;"
      strprint = "|||||||" & "- " & mRemark & ""
      
      If Not mRemark = "" Then
         Call CalText_MAdj(mVSP, strformat, "- " & mRemark, 8, "|||||||0.90", retData())
         Call CalTable(mVSP, mcol(), strformat, strprint, CalTableHei)
         Call CalTable(mVSP, mcol(), strformat, "|||||||", CalRowHei)
         
         For i = 1 To ((CyEnd - cy) / CalRowHei)
            If i > UBound(retData) Then Exit For
            Call .AddTable_MAdj(strformat, "|||||||" & retData(i - 1), mcol(), "|||||||0.90")
         Next i
      End If
                     
      .currentY = CyEnd
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintRemark")
   Err.Raise gErrhandler.LastErrNo, "PrintRemark", gErrhandler.LastErrMsg
End Sub

Private Sub PrintRemarkV2(ByVal pStrFormat As String)
On Error GoTo ErrHandle
   Dim strformat As String
   Dim sArrRemark() As String
   Dim i As Long
   
   If mRemark <> "" Then
      strformat = "^7|<80|<12;"
   
      With mVSP
            Call .AddTable(pStrFormat, "", "|||||||;", mcol())
                     
            Call CalText_MAdj(mVSP, strformat, "|หมายเหตุ " & mRemark & "|;", 2, "0|1.0|0", sArrRemark, True)
            For i = 0 To UBound(sArrRemark)
               .StartTable
                  Call .AddTable(pStrFormat, "", "|||||||;", mcol())
                  Call .TableCell(6, tcColSpan, 1, 2, 1, 7)
                  Call .TableCell(sArrRemark(i), tcText, 1, 2)
                  Call .TableCell(taLeftMiddle, tcColAlign, 1, 2)
               .EndTable
            Next i
      End With
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintRemarkV2")
   Err.Raise gErrhandler.LastErrNo, "PrintRemarkV2", gErrhandler.LastErrMsg
End Sub

Public Function ShowData() As Boolean
On Error GoTo ErrHandle
   
   Dim cy As Double
   Dim CyEnd As Double
   
   Dim strprint As String
   Dim strformat As String
   
   Dim dTotalUnitPrice As Double
   Dim sTotalUnitPrice As String
   Dim sUnitPrice As String
   
   Dim RemainRow As Long
   Dim Cal1Row As Double
   
   Dim iItemCount As Long
   Dim mPrevOffice_ID As String
   Dim mNowOffice_ID As String
   Dim PayQuantity As String
   Dim dblPayQuantity As Double

   Dim mPrevKOffice_ID As String
   Dim PrintedRemark As Boolean
   Dim P_COUNT As Long
   
   Dim dCalHeigth As Double
   
   Dim i As Long, j As Long, k As Long

   With mVSP

      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .TableBorder = tbAll
   
      If Not GetData Then
         GoTo BEFORE_EXIT
      End If
   
      mRecordCount = mcArray.ItemCount
      mTotalItem = 0
      mTotalPrice = 0

      .StartDoc
      
         cy = .currentY
      
         strformat = "^7|<29|<7|>9|>9|>13|>13|<12;"
         mPrintEmpty = "|||||||;"
         j = 1: k = 1
         For i = 1 To mRecordCount
            mPrevOffice_ID = mcArray(i, TCOL.C_OFFICE_MAT_ID)
         
            mPrevKOffice_ID = ""
            
            mTotalItem = mTotalItem + val(mcArray(i, TCOL.C_QUANTITY))
            
            For k = j To mCArrayP.ItemCount
               dblPayQuantity = 0
               If mPrevOffice_ID = mCArrayP(k, TCOL_P.C_OFFICE_MAT_ID_P) Then
                  
                  sUnitPrice = Format_Number(mCArrayP(k, TCOL_P.C_UNIT_PRICE_P), , , True)
                  
                  dblPayQuantity = CDbl(mCArrayP(k, TCOL_P.C_QUANTITY_STOCK_P)) + CDbl(mCArrayP(k, TCOL_P.C_QUANTITY_PURCHASE_P))
                  PayQuantity = Format_Number(dblPayQuantity, 0, , True)
                  
                  sTotalUnitPrice = Format_Number(dblPayQuantity * val(mCArrayP(k, TCOL_P.C_UNIT_PRICE_P)), , , True)
                  mTotalPrice = mTotalPrice + (dblPayQuantity * val(mCArrayP(k, TCOL_P.C_UNIT_PRICE_P)))
                                                  
                  If mPrevKOffice_ID = "" Then 'req = 1 and pay = 1 or 1st pay
                     strprint = "" & mcArray(i, TCOL.C_ORDER_NO) & _
                               "|" & mcArray(i, TCOL.C_OFFICE_MAT_NAME) & _
                               "|" & mcArray(i, TCOL.C_UNIT_SHORT_NAME) & _
                               "|" & Format_Number(mcArray(i, TCOL.C_QUANTITY), 0, , True) & _
                               "|" & PayQuantity & _
                               "|" & sUnitPrice & _
                               "|" & sTotalUnitPrice & _
                               "|" & ""
                     mPrevKOffice_ID = mCArrayP(k, TCOL_P.C_OFFICE_MAT_ID_P)
                  ElseIf mPrevKOffice_ID = mCArrayP(k, TCOL_P.C_OFFICE_MAT_ID_P) Then 'pay > 1
                     strprint = "" & "" & _
                               "|" & "" & _
                               "|" & "" & _
                               "|" & "" & _
                               "|" & PayQuantity & _
                               "|" & sUnitPrice & _
                               "|" & sTotalUnitPrice & _
                               "|" & ""
                     mPrevKOffice_ID = mCArrayP(k, TCOL_P.C_OFFICE_MAT_ID_P)
                  Else
                     Exit For
                  End If
                  
                  If i = mRecordCount And k = mCArrayP.ItemCount Then
                     dCalHeigth = 0
                     Call PrintDetailFooter(strformat, strprint, True, dCalHeigth)
                     If (dCalHeigth + .currentY) > (.PageHeightBeforeNewPage) Then
                        .NewPage
                     End If
                     Call PrintDetailFooter(strformat, strprint, False)
                  Else
                     Call .AddTable(strformat, "", strprint, mcol())
                  End If
                  
                  j = j + 1
                  
               Else
                  Exit For
                  
               End If
            Next k
            
            
            If (mPrevKOffice_ID = "") Then 'k = mCArrayP.ItemCount Or mCArrayP.ItemCount = 0 Or
               sUnitPrice = ""
               PayQuantity = ""
               sTotalUnitPrice = ""
               dblPayQuantity = 0
               
               strprint = "" & mcArray(i, TCOL.C_ORDER_NO) & _
                      "|" & mcArray(i, TCOL.C_OFFICE_MAT_NAME) & _
                      "|" & mcArray(i, TCOL.C_UNIT_SHORT_NAME) & _
                      "|" & Format_Number(mcArray(i, TCOL.C_QUANTITY), 0, , True) & _
                      "|" & PayQuantity & _
                      "|" & sUnitPrice & _
                      "|" & sTotalUnitPrice & _
                      "|" & ""
                      
               If i = mRecordCount Then
                  dCalHeigth = 0
                  Call PrintDetailFooter(strformat, strprint, True, dCalHeigth)
                  If (dCalHeigth + .currentY) > (.PageHeightBeforeNewPage) Then
                     .NewPage
                  End If
                  Call PrintDetailFooter(strformat, strprint, False)
               Else
                  Call .AddTable(strformat, "", strprint, mcol())
               End If
            End If
         Next i
         
      .EndDoc
   
   End With
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetailFooter(ByVal pformat As String, ByVal pPrint As String, Optional ByVal isCalHeight As Boolean = False, Optional ByRef pHeight As Double)
On Error GoTo ErrHandle
   
   Dim sFormat As String
   Dim sPrint As String
   Dim i As Integer
   
   Dim sArrRemark() As String
   
   With mVSP
      '' === Last Record
      sFormat = pformat
      sPrint = pPrint
      Call PrintWithOption(isCalHeight, sFormat, sPrint, pHeight)
      
      '' === New Line after Last Record
      sFormat = pformat
      sPrint = mPrintEmpty
      Call PrintWithOption(isCalHeight, sFormat, sPrint, pHeight)
      
      '' === Remark
      If mRemark <> "" Then
         sFormat = "^7|<80|<12;"
         sPrint = "|หมายเหตุ " & mRemark & "|;"
         Call CalText_MAdj(mVSP, sFormat, sPrint, 2, "0|0.9|0", sArrRemark, True)
         For i = 0 To UBound(sArrRemark)
            sPrint = "|" & sArrRemark(i) & "|;"
            Call PrintWithOption(isCalHeight, sFormat, sPrint, pHeight)
         Next i
         
         '' === New Line after Remark
         sFormat = pformat
         sPrint = mPrintEmpty
         Call PrintWithOption(isCalHeight, sFormat, sPrint, pHeight)
      End If
      
      If isCalHeight Then
         Call PrintDetailFooterEx(isCalHeight, pHeight)
      Else
         pHeight = 0
         sFormat = pformat
         sPrint = mPrintEmpty
         
         Call PrintDetailFooterEx(True, pHeight)
         Call PrintWithOption(True, sFormat, sPrint, pHeight)
         Do While .currentY + pHeight < .PageHeightBeforeNewPage
            ' === New Line
            Call PrintWithOption(False, sFormat, sPrint, 0)
         Loop
         Call PrintDetailFooterEx(False)
      End If
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailFooter")
   Err.Raise gErrhandler.LastErrNo, "PrintDetailFooter", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetailFooterEx(Optional ByVal isCalHeight As Boolean = False, Optional ByRef pHeight As Double)
On Error GoTo ErrHandle
   
   Dim sFormat As String
   Dim sPrint As String
   Dim i As Integer
   
   With mVSP
      '' === Total Info
      sFormat = "<74|>13|<12;"
      sPrint = "" & "รวม" & ConvertNumtoString(CDbl(mRecordCount)) & "รายการ จำนวน" & ConvertNumtoString(CDbl(mTotalItem)) & "หน่วย" & "|" & Format_Number(CStr(mTotalPrice)) & "|;"
      Call PrintWithOption(isCalHeight, sFormat, sPrint, pHeight)
      
      '' === Sign Info
      Call PrintSign(mRecordCount, isCalHeight, pHeight)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailFooterEx")
   Err.Raise gErrhandler.LastErrNo, "PrintDetailFooterEx", gErrhandler.LastErrMsg
End Sub

Private Sub PrintWithOption(ByVal isCal As Boolean, ByVal pformat As String, ByVal pPrint As String, ByRef pHeight As Double)
On Error GoTo ErrHandle
   
   If isCal Then
      Call CalTable(mVSP, mcol(), pformat, pPrint, pHeight)
   Else
      Call mVSP.AddTable(pformat, "", pPrint, mcol())
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintWithOption")
   Err.Raise gErrhandler.LastErrNo, "PrintWithOption", gErrhandler.LastErrMsg
End Sub






















