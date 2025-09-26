VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF606"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSF606"
Private Const SCREEN_ID = "EMSF606"
Private Const TITLE_NAME = " ขอบเขตของงานหรือรายละเอียดคุณลักษณะ"
Private Const C_ORIENTATION = orPortrait

Private Const C_HEAD_FILE_FORMAT As String = "<100" & VSP_NEW_LINE
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String

Private Const SERVICE_F101_ORDER_N = 0
Private Const SERVICE_ITEM_NO = 1
Private Const SERVICE_DESCRIPTION = 2
Private Const SERVICE_QUANTITY = 3
Private Const SERVICE_UNIT = 4
Private Const SERVICE_COL_COUNT = 5

Private Const CONST_F101_ORDER_N = 0
Private Const CONST_ITEM_NO = 1
Private Const CONST_DESCRIPTION = 2
Private Const CONST_QUANTITY = 3
Private Const CONST_UNIT = 4
Private Const CONST_COL_COUNT = 5

Private Const CONST_FIX_ROW_HEIGHT = 400

Private mReqType As String
Private mTableHead As String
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
'   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
'   Dim blnFItalic As Boolean
'   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
'   Dim lpos() As Long
   
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = True
      .TextAlign = taCenterTop
      mVSP.TableBorder = tbNone
      Call mVSP.AddTable("0|^100|0" & VSP_NEW_LINE, "", "|" & TITLE_NAME & "|" & VSP_NEW_LINE, pCol())

      .FontBold = False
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
   
   If Not CallService(gSASc, "E6_RepEMSF606", lngSint, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT

'   Output Data
   
   mReqType = gSASc.SASDGetValue(lngSout, "REQ_TYPE")
   Set mCArray = New CgrdArray
   Set cls = New clsPipeData
   
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   Rowcount = val(sData)
   mCArray.init (CONST_COL_COUNT)
   mCArray.Clear
   
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   With cls
      If Not .init(gSASc, ColumnPipe, Rowcount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(SERVICE_F101_ORDER_N, "F101_ORDER_N")
      Call .SetValue(SERVICE_ITEM_NO, "ITEM_NO")
      Call .SetValue(SERVICE_DESCRIPTION, "DESCRIPTION")
      Call .SetValue(SERVICE_QUANTITY, "QUANTITY")
      Call .SetValue(SERVICE_UNIT, "UNIT")
      
      For i = 0 To Rowcount - 1
         pData(CONST_F101_ORDER_N) = Format_Number(.GetValue(SERVICE_F101_ORDER_N), 0)
         pData(CONST_ITEM_NO) = .GetValue(SERVICE_ITEM_NO)
         pData(CONST_DESCRIPTION) = .GetValue(SERVICE_DESCRIPTION)
         pData(CONST_QUANTITY) = Format_Number(.GetValue(SERVICE_QUANTITY), 0)
         pData(CONST_UNIT) = .GetValue(SERVICE_UNIT)
         
         mCArray.Add pData
         
      Next i
   
   End With
   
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

   COLUMN_FORMAT = "^10|^20|^50|^10|^10" & VSP_NEW_LINE
   DETAIL_FORMAT = "^10|<20|<50|^10|^10" & VSP_NEW_LINE
   
   Operate = False
   
   If Not GetData(errcode) Then Exit Function
   
   If mReqType = "P" Then
      mTableHead = "ลำดับ" & vbCrLf & "ที่|หมายเลขเครื่องจักรกล|รายการ|จำ" & vbCrLf & "นวน|หน่วย" & vbCrLf & "นับ"
   Else
      mTableHead = "ลำดับ" & vbCrLf & "ที่|หมายเลขอะไหล่|รายการ|จำ" & vbCrLf & "นวน|หน่วย" & vbCrLf & "นับ"
   End If
   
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
         
         .TableBorder = tbAll
         For i = 1 To mCArray.ItemCount
            If .currentY + TextHeight + (CONST_FIX_ROW_HEIGHT * 2) > .PageHeight - .MarginBottom And i + 2 > mCArray.ItemCount Then
               .NewPage
            End If
            
            strprint = mCArray(i, CONST_F101_ORDER_N) & "|"
            
            If mReqType = "P" Then
               strprint = strprint & Format_MachineEx(mCArray(i, CONST_ITEM_NO)) & "|"
            Else
               strprint = strprint & mCArray(i, CONST_ITEM_NO) & "|"
            End If
            strprint = strprint & mCArray(i, CONST_DESCRIPTION) & "|" & _
               mCArray(i, CONST_QUANTITY) & "|" & _
               mCArray(i, CONST_UNIT)

            'Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , False, True)
            Call mVSP.AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "||0.96||")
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

   mVSP.FontSize = G_FONTSIZEDETAIL
   mVSP.FontBold = True
   mVSP.TableBorder = tbAll
   m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos(), VSP_NEW_LINE)
  
   Call mVSP.AddTable(m_strFormats(1), "", mTableHead, pCol())

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub
