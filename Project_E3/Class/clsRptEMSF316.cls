VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF316"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF316"
Private Const C_REPORT_NO As String = "EMSF316"
Private Const REPORT_NAME As String = "กำหนดชนิดน้ำมัน"
Private Const SCREEN_ID As String = ""

Private Const CONST_FORMAT_HEADER = "^7|^15|^30|^10|^8|^30" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^7|<15|<30|^10|^8|<30" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<25|^50|>25" & VSP_NEW_LINE



Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private curY As Double
Private mAGrd As CGrdArray
Private mCol() As Long

Private Const CONST_COL_COUNT = 13
Private Const CONST_PTG_ORDER = 0
Private Const CONST_PTG_CODE = 1
Private Const CONST_PTG_DESC = 2
Private Const CONST_UNIT_SNAME = 3
Private Const CONST_STATUS = 4
Private Const CONST_REMARK = 5
Private Const CONST_CREATE_USER = 6
Private Const CONST_CREATE_DATE = 7
Private Const CONST_UPDATE_USER = 8
Private Const CONST_UPDATE_DATE = 9

Private Const CONST_PTG_ID = 10
Private Const CONST_UNIT_ID = 11
Private Const CONST_STATUS_ID = 12

Private mLastYofData As Double
Private mLastYofHeader As Double




Private Sub Class_Initialize()
On Error GoTo ErrHandle

   mblnPrintHeader = True
   mblnNewPage = True
   Set mAGrd = New CGrdArray
   Call mAGrd.init(CONST_COL_COUNT)
   
   

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mAGrd = Nothing
   Exit Sub

ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mParam.Add(Item, Key)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function






Private Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Preview_Report(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Preview_Report(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function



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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub




Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   Call PrintFooterGlobal(mVSP, C_REPORT_NO)

   Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 1, mLastYofHeader, mLastYofData) 'left
   Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 3, mLastYofHeader, mLastYofData) 'right
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mLastYofData, mVSP.PageWidth - mVSP.MarginRight, mLastYofData) 'bottom
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle




   If Not mCancelPrintHeaderReport Then
      Call PrintHeaderReport
      
   End If

   If Not mCancelPrintHeaderTable Then
      Call PrintHeaderTable
   End If



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub



Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String

   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE

With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
     
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
     
     .FreeLine
         
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder

End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub






Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tmpstr As String
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = 12
   mVSP.FontBold = False

   curY = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)  'เส้นปิดบน
   
   tmpstr = "ลำดับที่|ชนิดน้ำมัน|ชื่อน้ำมัน|หน่วยนับ|ใช้/ยกเลิก|หมายเหตุ" & VSP_NEW_LINE
   Call mVSP.AddTable(CONST_FORMAT_HEADER, "", tmpstr, mCol(), , , , , , True)
   
   
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   

   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb
   
   mLastYofHeader = mVSP.currentY

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle


   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim lngRecordCount As Long
   Dim cls As clsPipeData

   GetData = False
   
   strServiceName = "E3_LstPetrolGrade"
   strServiceOption = "1"
   
   mAGrd.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRecordCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_PTG_ORDER, "PETROL_GRADE_ORDER")
      Call .SetValue(CONST_PTG_CODE, "PETROL_GRADE_CODE")
      Call .SetValue(CONST_PTG_DESC, "PETROL_GRADE_DESC")
      Call .SetValue(CONST_UNIT_SNAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_REMARK, "REMARK")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATE, "CREATE_DATE")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_PTG_ID, "PETROL_GRADE_ID")
      Call .SetValue(CONST_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_STATUS_ID, "STATUS")
      
      For i = 1 To lngRecordCount
      
         lngRow = i - 1
         
         pData(CONST_PTG_ORDER) = .GetValue(CONST_PTG_ORDER)
         pData(CONST_PTG_CODE) = .GetValue(CONST_PTG_CODE)
         pData(CONST_PTG_DESC) = .GetValue(CONST_PTG_DESC)
         pData(CONST_UNIT_SNAME) = .GetValue(CONST_UNIT_SNAME)
         pData(CONST_REMARK) = .GetValue(CONST_REMARK)
         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATE) = UserDateToThai(.GetValue(CONST_CREATE_DATE))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATE) = UserDateToThai(CONST_UPDATE_DATE)
         
         pData(CONST_PTG_ID) = .GetValue(CONST_PTG_ID)
         pData(CONST_UNIT_ID) = .GetValue(CONST_UNIT_ID)
         pData(CONST_STATUS_ID) = .GetValue(CONST_STATUS_ID)
         
         If pData(CONST_STATUS_ID) = FLAG_Y Then
            pData(CONST_STATUS) = gOK
         ElseIf pData(CONST_STATUS_ID) = FLAG_N Then
            pData(CONST_STATUS) = gCancel
         End If
         
         If Not mAGrd.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
         
      Next i
      
   End With
   
   GetData = True



BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Preview_Report(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long
Dim tmpstr As String
Dim i As Long
Dim pSumBF As Double
Dim pSumT As Double
Dim pSumTF As Double
Dim pSumAmt As Double

   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   
   Call SET_FormatPage
   
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL

   mVSP.TableBorder = tbNone
   
   For i = 1 To mAGrd.ItemCount
   
      
      Call PrintDetail(i)
      
   Next i
   
   mVSP.EndDoc
   
   Call PrintOverlayPageNo(mVSP)
   
   Preview_Report = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail(row As Long)
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String
   
   sDetail = Format_Number(mAGrd(row, CONST_PTG_ORDER), 0) & "|" & mAGrd(row, CONST_PTG_CODE) & "|" & mAGrd(row, CONST_PTG_DESC) & "|" & mAGrd(row, CONST_UNIT_SNAME) & "|" & mAGrd(row, CONST_STATUS) & "|" & mAGrd(row, CONST_REMARK) & VSP_NEW_LINE
   
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************

   .FontBold = False
   .FontSize = 12
   .TableBorder = tbColumns
   

   mLastYofData = .currentY 'Protect newpage after addtable
   Call .AddTable_MAdj(CONST_FORMAT_DETAIL, sDetail, mCol(), "||0.90|||")
   mLastYofData = .currentY
      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
  
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

   With mVSP
      .PaperSize = pprA4
      .Orientation = orPortrait
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub




