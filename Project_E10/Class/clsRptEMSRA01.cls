VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSRA01"
Private Const MODULE_NAME As String = "clsRptEMSRA01"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mcol() As Long

Private mcArray As CgrdArray

Private Const CONST_ADJ_Y As Double = 100
Private Const CONST_CONDITION_FORMAT As String = "<7|<78|<15;"
Private Const CONST_HEADER_FORMAT As String = "^17|^17|^22|^10|^12|^8|^8|^7;"
Private Const CONST_DETAIL_FORMAT As String = "<17|<17|<22|<10|<12|>8|>8|<7;"

Private mOfficeMatTypeCodeFr As String
Private mOfficeMatTypeCodeTo As String
Private mOfficeMatId As String
Private mOfficeMatCode As String
Private mOfficeMatName As String
Private mStatus As String

Private mCondition As String
Private mFlagLastPage As Boolean

Private Enum TCOL
   C_OFFICE_MAT_TYPE_NAME = 0
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_SIZE
   C_LOWER_LIMIT
   C_UPPER_LIMIT
   C_STATUS

   C_COUNT
End Enum

Public Property Let P_CONDITION(pValue As String)
   mCondition = pValue
End Property

Public Property Let P_OFFICE_MAT_TYPE_CODE_FR(pValue As String)
   mOfficeMatTypeCodeFr = pValue
End Property

Public Property Let P_OFFICE_MAT_TYPE_CODE_TO(pValue As String)
   mOfficeMatTypeCodeTo = pValue
End Property

Public Property Let P_OFFICE_MAT_ID(pValue As String)
   mOfficeMatId = pValue
End Property

Public Property Let P_OFFICE_MAT_CODE(pValue As String)
   mOfficeMatCode = pValue
End Property

Public Property Let P_OFFICE_MAT_NAME(pValue As String)
   mOfficeMatName = pValue
End Property

Public Property Let P_STATUS(pValue As String)
   mStatus = pValue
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
   Call mcArray.init(TCOL.C_COUNT)
   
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

Private Function GetData(Optional lngErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim pData() As String
Dim i As Long
Dim RowCount As Long
Dim cls As clsPipeData

GetData = False

   sServiceName = "E10_RepEMSRA01"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE_FR", mOfficeMatTypeCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE_TO", mOfficeMatTypeCodeTo) Then GoTo BEFORE_EXIT
   
   If Not Trim$(mOfficeMatId) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", mOfficeMatId) Then GoTo BEFORE_EXIT
   Else
      If Not Trim$(mOfficeMatCode) = "" Then
         If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", mOfficeMatCode) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_NAME", mOfficeMatName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", mStatus) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngErrCode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   Set cls = New clsPipeData
   ReDim pData(TCOL.C_COUNT) As String
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, TCOL.C_COUNT, lngSout)
      
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(TCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_SIZE, "OFFICE_MAT_SIZE")
      Call .SetValue(TCOL.C_LOWER_LIMIT, "LOWER_LIMIT")
      Call .SetValue(TCOL.C_UPPER_LIMIT, "UPPER_LIMIT")
      Call .SetValue(TCOL.C_STATUS, "STATUS")
      
      For i = 0 To RowCount - 1
      
         pData(TCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(TCOL.C_OFFICE_MAT_CODE) = .GetValue(TCOL.C_OFFICE_MAT_CODE)
         pData(TCOL.C_OFFICE_MAT_NAME) = .GetValue(TCOL.C_OFFICE_MAT_NAME)
         pData(TCOL.C_UNIT_SHORT_NAME) = .GetValue(TCOL.C_UNIT_SHORT_NAME)
         pData(TCOL.C_OFFICE_MAT_SIZE) = .GetValue(TCOL.C_OFFICE_MAT_SIZE)
         pData(TCOL.C_LOWER_LIMIT) = Format_Number(.GetValue(TCOL.C_LOWER_LIMIT), 0)
         pData(TCOL.C_UPPER_LIMIT) = Format_Number(.GetValue(TCOL.C_UPPER_LIMIT), 0)
         pData(TCOL.C_STATUS) = GetCondition(.GetValue(TCOL.C_STATUS), "Y", "N", "ใช้งาน", "ยกเลิก")
         
         mcArray.Add pData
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

   Call PrintHeaderGlobal(mVSP, "ทะเบียนวัสดุสำนักงาน", "", ThaiDate(gCurrentDate))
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
Dim strprint As String
Dim strFormat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      
      .StartTable
         
         Call .AddTable(CONST_CONDITION_FORMAT, "", "เงื่อนไข : |" & mCondition & "|;", mcol())

      .EndTable
      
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
      .FontSize = 12
      .FontBold = False
      
      .StartTable
         
         strprint = "ประเภทวัสดุ" & vbCrLf & "สำนักงาน|หมายเลขวัสดุ" & vbCrLf & "สำนักงาน|ชื่อวัสดุสำนักงาน|หน่วยนับ|ขนาด/" & vbCrLf & "ลักษณะ|จำนวน||สถานะ;"
         Call .AddTable(CONST_HEADER_FORMAT, "", strprint, mcol())
         
         strprint = "|||||อย่างสูง|อย่างต่ำ|;"
         Call .AddTable(CONST_HEADER_FORMAT, "", strprint, mcol())
      
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
         Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
         Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
         Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
         
         Call .TableCell(2, tcColSpan, 1, 6, 1, 7)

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

Public Function ShowData(Optional ByRef pErrCode As Long) As Boolean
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
   
      Call GetData(pErrCode)
   
      RecordCount = mcArray.ItemCount
      
      .StartDoc
         mFlagLastPage = False
         
         For i = 0 To RecordCount - 1
         
            strprint = "" & mcArray(i + 1, TCOL.C_OFFICE_MAT_TYPE_NAME) & _
                       "|" & mcArray(i + 1, TCOL.C_OFFICE_MAT_CODE) & _
                       "|" & mcArray(i + 1, TCOL.C_OFFICE_MAT_NAME) & _
                       "|" & mcArray(i + 1, TCOL.C_UNIT_SHORT_NAME) & _
                       "|" & mcArray(i + 1, TCOL.C_OFFICE_MAT_SIZE) & _
                       "|" & mcArray(i + 1, TCOL.C_UPPER_LIMIT) & _
                       "|" & mcArray(i + 1, TCOL.C_LOWER_LIMIT) & _
                       "|" & mcArray(i + 1, TCOL.C_STATUS) & ";"
            
            Call .AddTable_MAdj(CONST_DETAIL_FORMAT, strprint, mcol(), "0.90||0.90||0.90|||")
         
         Next i
         
         mFlagLastPage = True
      .EndDoc
   
   End With
   
   Call PrintOverlayPageNo(mVSP, , mVSP.MarginTop) 'Only for EMSRA01
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
