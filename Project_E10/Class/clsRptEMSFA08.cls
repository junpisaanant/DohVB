VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA08"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSFA08"
Private Const MODULE_NAME As String = "clsRptEMSFA08"

Private Const CONST_CONDITION_FORMAT As String = "<7|^78|<15;"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mcol() As Long
Private curY As Long
Private mCondition As String
Private mCArray As CgrdArray

Private Const CONST_ADJ_Y As Double = 100

Private mF101_ID As String

Private Enum TCOL
   C_F101_ORDER_N = 0
   C_DESCRIPTION
   C_UNIT_NAME
   C_QUANTITY
   C_PRICE
   
   C_COUNT
End Enum

Public Property Let P_F101_ID(pValue As String)
   mF101_ID = pValue
End Property

Public Property Set SetVsp(RHS As SVSP)
   Set mVSP = RHS
End Property

Public Property Get GetVSP() As SVSP
   Set GetVSP = mVSP
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mCArray = New CgrdArray
   Call mCArray.init(TCOL.C_COUNT)
   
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

Private Function GetData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim pData() As String
Dim i As Long
Dim RowCount As Long
Dim cls As clsPipeData

GetData = False

   sServiceName = "E10_RepEMSFA08"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", mF101_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   Set cls = New clsPipeData
   ReDim pData(TCOL.C_COUNT) As String


   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, TCOL.C_COUNT, lngSout)
      
      Call .SetValue(TCOL.C_F101_ORDER_N, "F101_ORDER_N")
      Call .SetValue(TCOL.C_DESCRIPTION, "DESCRIPTION")
      Call .SetValue(TCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(TCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(TCOL.C_PRICE, "PRICE")
      
      For i = 0 To RowCount - 1
         pData(TCOL.C_F101_ORDER_N) = .GetValue(TCOL.C_F101_ORDER_N)
         pData(TCOL.C_DESCRIPTION) = .GetValue(TCOL.C_DESCRIPTION)
         pData(TCOL.C_UNIT_NAME) = .GetValue(TCOL.C_UNIT_NAME)
         pData(TCOL.C_QUANTITY) = .GetValue(TCOL.C_QUANTITY)
         pData(TCOL.C_PRICE) = .GetValue(TCOL.C_PRICE)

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
      
'      Call PrintFooterGlobal(mvsp, SCREEN_ID)
'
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

   Call PrintHeaderGlobal(mVSP, "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการซื้อ / จ้าง", "", "", , , "<5|^90|>5;", , , , , False, False)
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
Dim ps As PenStyleSettings
Dim cy As Double
Dim strprint As String
Dim strFormat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      ps = .penStyle
      
      .TableBorder = tbNone
      .FontSize = G_FONTSIZEDETAIL + 2
      .FontBold = False
      
      .StartTable
         
         strprint = "|เลขที่|||วันที่|||พ.ศ.||"
         strFormat = "<3|<6|<24|<2|<6|<24|<3|<6|<24|<2;"
         cy = .currentY
         .currentY = .currentY + 314
         Call .AddTable(strFormat, "", strprint, mcol())
      
         .penStyle = psDot
         .currentY = .currentY - CONST_ADJ_Y
         
         Call DrawLineHorizonSpecial(mVSP, mcol(), strFormat, 3, 3)
         Call DrawLineHorizonSpecial(mVSP, mcol(), strFormat, 6, 6)
         Call DrawLineHorizonSpecial(mVSP, mcol(), strFormat, 9, 10)
         
         .currentY = cy
         
      .EndTable
      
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
Dim strprint As String
Dim strFormat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 14
      .FontBold = False
   
      .StartTable
         
         strFormat = "^6|^7|^9|^40|^7|^8|^11|^13;"
         strprint = "ลำดับ|จำนวน|หน่วย |รายการ|ยี่ห้อ|ผลิตใน" & vbCrLf & "ประเทศ|ราคา|;"
         Call .AddTable(strFormat, "", strprint, mcol())
         
         strprint = "|| ||||หน่วยละ|รวม;"
         Call .AddTable(strFormat, "", strprint, mcol())
         
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
         Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
         Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
         Call .TableCell(2, tcRowSpan, 1, 6, 2, 6)
         
         Call .TableCell(2, tcColSpan, 1, 7, 1, 8)
         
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

Public Function ShowData() As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long

Dim strprint As String
Dim strFormat As String

Dim i As Long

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
   
      RecordCount = mCArray.ItemCount
      
      .StartDoc
      
         For i = 1 To RecordCount
         
            strFormat = "^6|>7|<9|<40|<7|<8|>11|>13;"
            strprint = "" & mCArray(i, TCOL.C_F101_ORDER_N) & _
                      "|" & Format_Number(mCArray(i, TCOL.C_QUANTITY), 0) & _
                      "|" & mCArray(i, TCOL.C_UNIT_NAME) & _
                      "|" & mCArray(i, TCOL.C_DESCRIPTION) & _
                      "|" & "" & _
                      "|" & "" & _
                      "|" & "" & _
                      "|" & ""
            
            Call .AddTable_MAdj(strFormat, strprint, mcol(), "0|0|0|0.9|0|0|0|0")
         Next i

      .EndDoc
   
   End With
   
'   Call PrintOverlayPageNo(mVSP, , 2150) 'Only for EMSFA08
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
