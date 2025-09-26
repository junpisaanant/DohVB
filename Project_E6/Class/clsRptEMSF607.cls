VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF607"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSF607"   'ใบแนบ พ1-28
Private Const SCREEN_ID = "EMSF607"
Private Const TITLE_NAME = " รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการซื้อ / จ้าง "
Private Const C_ORIENTATION = orPortrait

Private Const C_HEAD_FILE_FORMAT As String = "<100" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^6|^7|^9|^44|^7|^8|^20" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1  As String = "^6|^7|^9|^44|^7|^8|^10|^10" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^6|>7|<9|<44|<7|<8|>10|>10" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 8
Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_NAME = 2
Private Const CONST_DESCRIPTION = 3
Private Const CONST_MAKE_NAME = 4
Private Const CONST_MADE_IN_TH = 5
Private Const CONST_PRICE = 6
Private Const CONST_TOTAL_PRICE = 7

Private Const CONST_P_COL_COUNT = 3
Private Const CONST_P_DOH_NO = 0
Private Const CONST_P_EQ_MAKE_NAME = 1
Private Const CONST_P_EQ_MODEL_NAME = 2

Private Const SERVICE_COL_COUNT = 4
Private Const SERVICE_NO = 0
Private Const SERVICE_QUANTITY = 1
Private Const SERVICE_UNIT = 2
Private Const SERVICE_DESCRIPTION = 3 '

Private Const CONST_FIX_ROW_HEIGHT = 400

Private mCgrdArray As CgrdArray
Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long


Dim Rowcount As Double
Dim Rowcount2 As Double
Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim strformat As String
Dim pCol() As Long
Dim pDataReturn() As String
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Private Sum_Unit As Double
Dim yy As Double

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
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   
'   Set mcgrdArray = New CgrdArray
   
   If Not Operate(errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   Previews = True

   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strF122_no As String
   Dim strF122_date As String
   
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      strF122_no = frmEMSS604.txtF122_no.Text
      strF122_date = DateDMY2YMD(frmEMSS604.txtDate(0).Text)
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      
      .TextAlign = taCenterTop
      .Text = TITLE_NAME & vbCrLf
      
      .TextAlign = taLeftTop
      .Text = Space$(5) & "เลขที่...............................................  "
      
      .TextAlign = taCenterTop
      .Text = Space$(5) & "วันที่...............................................  "
      
      .TextAlign = taRightTop
      .Text = Space$(5) & "พ.ศ....................................  " & vbCrLf
      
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



Private Function GetData(erlngSout As Long) As Boolean
On Error GoTo ErrHandle

   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim lngSint As Long
   Dim lngSout As Long
   Dim i As Long
   Dim sData As String
   Dim cls As clsPipeData
   Dim mQuantity As Double
   Dim mPrice As Double
   Dim mTotalPrice As Double
   Dim pDataP() As String
   
   GetData = False
   
   lngSint = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSint) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, lngSint, "F101_ID", mParam("F101_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSint, "PROCURE_TYPE", mParam("PROCURE_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSint, "REQ_TYPE", mParam("REQ_TYPE")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E6_RptEMSF607", lngSint, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT

'   Output Data
   
   gCurrReq_Type = mParam("REQ_TYPE")
   
   
   Set mCgrdArray = New CgrdArray
   Set cls = New clsPipeData
   
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT_N")
   Rowcount = val(sData)
   mCgrdArray.init (CONST_COL_COUNT)
   mCgrdArray.Clear
   
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   With cls
      If Not .init(gSASc, ColumnPipe, Rowcount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_NO, "F101_ORDER_N")
      Call .SetValue(CONST_DESCRIPTION, "DESCRIPTION")
      Call .SetValue(CONST_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(CONST_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(CONST_QUANTITY, "QUANTITY")
      Call .SetValue(CONST_PRICE, "PRICE")
      
      For i = 0 To Rowcount - 1
         pData(CONST_NO) = Format_Number(.GetValue(CONST_NO), 0)
         pData(CONST_DESCRIPTION) = .GetValue(CONST_DESCRIPTION)
         pData(CONST_MAKE_NAME) = .GetValue(CONST_MAKE_NAME)
         pData(CONST_UNIT_NAME) = .GetValue(CONST_UNIT_NAME)
         mQuantity = .GetValue(CONST_QUANTITY)
         pData(CONST_QUANTITY) = Format_Number(CStr(mQuantity), 0)
         mPrice = .GetValue(CONST_PRICE)
         pData(CONST_PRICE) = Format_Number(CStr(mPrice))
         mTotalPrice = mQuantity * mPrice
         pData(CONST_TOTAL_PRICE) = Format_Number(CStr(mTotalPrice))
         
         mCgrdArray.Add pData
         
      Next i
   
   End With
   
   Set mCArray = New CgrdArray
   mCArray.init (CONST_P_COL_COUNT)
   mCArray.Clear
   
   Set cls = New clsPipeData
   
   ReDim pDataP(0 To CONST_P_COL_COUNT) As String
   Rowcount2 = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT_P"))
   
   If Rowcount2 > 0 Then
      With cls
         If Not .init(gSASc, ColumnPipe, Rowcount2, CONST_P_COL_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
         
         Call .SetValue(CONST_P_DOH_NO, "DOH_NO")
         Call .SetValue(CONST_P_EQ_MAKE_NAME, "EQ_MAKE_NAME")
         Call .SetValue(CONST_P_EQ_MODEL_NAME, "EQ_MODEL_NAME")
         
         For i = 0 To Rowcount2 - 1
            pDataP(CONST_P_DOH_NO) = Format_Machine(.GetValue(CONST_P_DOH_NO))
            pDataP(CONST_P_EQ_MAKE_NAME) = .GetValue(CONST_P_EQ_MAKE_NAME)
            pDataP(CONST_P_EQ_MODEL_NAME) = .GetValue(CONST_P_EQ_MODEL_NAME)
            
            mCArray.Add (pDataP)
         Next i
         
      End With
   End If
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSint, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSint, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Getdata")
   Err.Raise gErrhandler.LastErrNo, "Getdata", gErrhandler.LastErrMsg
End Function

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim TextHeight As Double

   Operate = False
   
         If Not GetData(errcode) Then Exit Function
      With mVSP
         .newlineSymbol = VSP_NEW_LINE
         .TableSep = VSP_TABLE_SEP
         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT
         .MarginRight = G_MARGINRIGHT
         .Orientation = C_ORIENTATION
         m_PWidth = mVSP.PageWidth
         m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
'/////////////////////////////////StartDoc//////////////////////////////////////

         .StartDoc (True)
         
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         
         ' Calculate หมายเหตุ
         TextHeight = 0
         strformat = "^10|<90" & VSP_NEW_LINE
         For i = 1 To mCArray.ItemCount
            If i = 1 Then
               strprint = "หมายเหตุ|รถหมายเลข " & mCArray(i, CONST_P_DOH_NO) & "  ยี่ห้อ " & mCArray(i, CONST_P_EQ_MAKE_NAME) & "  รุ่น " & mCArray(i, CONST_P_EQ_MODEL_NAME) & "" & VSP_NEW_LINE
            Else
               strprint = "|รถหมายเลข " & mCArray(i, CONST_P_DOH_NO) & "  ยี่ห้อ " & mCArray(i, CONST_P_EQ_MAKE_NAME) & "  รุ่น " & mCArray(i, CONST_P_EQ_MODEL_NAME) & "" & VSP_NEW_LINE
            End If
            Call CalTable(mVSP, pCol, strformat, strprint, TextHeight)
         Next i
         ' End Calculate หมายเหตุ
         
         .TableBorder = tbAll
            For i = 1 To mCgrdArray.ItemCount
               If .currentY + TextHeight + (CONST_FIX_ROW_HEIGHT * 2) > .PageHeight - .MarginBottom And i + 2 > mCgrdArray.ItemCount Then
                  .NewPage
               End If
               
               strprint = mCgrdArray(i, CONST_NO) & "|" & _
                           mCgrdArray(i, CONST_QUANTITY) & "|" & _
                           mCgrdArray(i, CONST_UNIT_NAME) & "|" & _
                           mCgrdArray(i, CONST_DESCRIPTION) & "|" & _
                           "" & "|" & _
                           "" & "|" & _
                           "" & "|" & "" & VSP_NEW_LINE
                           'mCgrdArray(i, CONST_MAKE_NAME) & "||" & _
                           'mCgrdArray(i, CONST_PRICE) & "|" & _
                           'mCgrdArray(i, CONST_TOTAL_PRICE) & "" & VSP_NEW_LINE
               'Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , False, True)
               Call mVSP.AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "|||0.96||||")
               Sum_Unit = Sum_Unit + val(mCgrdArray(i, CONST_QUANTITY))
            Next i
         
         yy = .currentY
         .TableBorder = tbNone
         .FontSize = 14
         strformat = "^6|>7|<9|<78" & VSP_NEW_LINE
         strprint = "|||" & "(รวมทั้งสิ้น " & Format_Number(Rowcount, 0, True) & " รายการ จำนวน " & Format_Number(Sum_Unit, 0, True) & " หน่วย)" & "" & VSP_NEW_LINE
         Call mVSP.AddTable(strformat, "", strprint, pCol(), , , , , False, True)
         
         Call DrawLineHorizonSpecial(mVSP, pCol, DETAIL_FORMAT, 1, 8)
         For i = 1 To 8
            Call DrawLineVerticalSpecial(mVSP, pCol, DETAIL_FORMAT, i, .currentY, yy)
         Next i
         Call mVSP.DrawLine(.PageWidth - .MarginRight, .currentY, .PageWidth - .MarginRight, yy)
         
         strformat = "^10|<90" & VSP_NEW_LINE
         For i = 1 To mCArray.ItemCount
            If i = 1 Then
               strprint = "หมายเหตุ|รถหมายเลข " & mCArray(i, CONST_P_DOH_NO) & "  ยี่ห้อ " & mCArray(i, CONST_P_EQ_MAKE_NAME) & "  รุ่น " & mCArray(i, CONST_P_EQ_MODEL_NAME) & "" & VSP_NEW_LINE
            Else
               strprint = "|รถหมายเลข " & mCArray(i, CONST_P_DOH_NO) & "  ยี่ห้อ " & mCArray(i, CONST_P_EQ_MAKE_NAME) & "  รุ่น " & mCArray(i, CONST_P_EQ_MODEL_NAME) & "" & VSP_NEW_LINE
            End If
            Call mVSP.AddTable(strformat, "", strprint, pCol)
         Next i
         
         
         
         .EndDoc
'///////////////////////////////  EndDoc  ///////////////////////////////////
      End With
   
   Operate = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim dblLastY As Double
Dim lpos() As Long
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub

         
      mVSP.FontSize = 14
      mVSP.TableBorder = tbBottom
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY + 20, mVSP.MarginLeft + m_LWidth, mVSP.currentY + 20
      dblLastY = mVSP.currentY
      mVSP.TableBorder = tbColumns
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "|||||ผลิตใน|ราคา" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol())
      mVSP.DrawLine mVSP.MarginLeft + (80 / 100 * m_LWidth), mVSP.currentY, mVSP.MarginLeft + (100 / 100 * m_LWidth), mVSP.currentY
      m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "ลำดับ|จำนวน|หน่วย |รายการ|ยี่ห้อ|ประเทศ|หน่วยละ|รวม" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())
      mVSP.DrawLine mVSP.MarginLeft, dblLastY, mVSP.MarginLeft, mVSP.currentY
      mVSP.DrawLine mVSP.MarginLeft + m_LWidth, dblLastY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub
