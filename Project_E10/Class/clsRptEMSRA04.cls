VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA04"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSRA04"
Private Const MODULE_NAME As String = "clsRptEMSRA04"

Private Const CONST_CONDITION_FORMAT As String = "<7|<93;"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mcol() As Long
Private curY As Long
Private mCondition As String
Private mcArray As CgrdArray

Private Const CONST_ADJ_Y As Double = 100

Private mOrgCodeFr As String
Private mOrgCodeTo As String
Private mOfficeMatTypeCodeFr As String
Private mOfficeMatTypeCodeTo As String
Private mOfficeMatId As String
Private mOfficeMatCode As String
Private mRecDateFR As String
Private mRecDateTO As String

Private mFlagLastPage As Boolean

Private Enum TCOL
   C_INV_ID = 0
   C_ORG_ID
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_REC_INV_D_ID
   C_REC_DATE
   C_REC_DOC_NO
   C_REC_DESC
   C_REC_QTY
   C_PAY_INV_D_ID
   C_PAY_DATE
   C_PAY_DOC_NO
   C_PAY_DESC
   C_PAY_QTY
   C_UNIT_PRICE


   C_COUNT
End Enum

Public Property Let P_CONDITION(pValue As String)
   mCondition = pValue
End Property

Public Property Let P_ORG_CODE_FR(pValue As String)
   mOrgCodeFr = pValue
End Property

Public Property Let P_ORG_CODE_TO(pValue As String)
   mOrgCodeTo = pValue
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

Public Property Let P_REC_DATE_FR(pValue As String)
   mRecDateFR = pValue
End Property

Public Property Let P_REC_DATE_TO(pValue As String)
   mRecDateTO = pValue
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

   sServiceName = "E10_RepEMSRA04"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", mOrgCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", mOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE_FR", mOfficeMatTypeCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE_TO", mOfficeMatTypeCodeTo) Then GoTo BEFORE_EXIT
   If Not Trim$(mOfficeMatId) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", mOfficeMatId) Then GoTo BEFORE_EXIT
   Else
      If Not Trim$(mOfficeMatCode) = "" Then
         If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", mOfficeMatCode) Then GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REC_DATE_FR", mRecDateFR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_DATE_TO", mRecDateTO) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngErrCode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   Set cls = New clsPipeData
   ReDim pData(TCOL.C_COUNT) As String

   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, TCOL.C_COUNT, lngSout)
      
      Call .SetValue(TCOL.C_INV_ID, "INV_ID")
      Call .SetValue(TCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(TCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(TCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(TCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(TCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(TCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(TCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(TCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(TCOL.C_REC_INV_D_ID, "REC_INV_D_ID")
      Call .SetValue(TCOL.C_REC_DATE, "REC_DATE")
      Call .SetValue(TCOL.C_REC_DOC_NO, "REC_DOC_NO")
      Call .SetValue(TCOL.C_REC_DESC, "REC_DESC")
      Call .SetValue(TCOL.C_REC_QTY, "REC_QTY")
      Call .SetValue(TCOL.C_PAY_INV_D_ID, "PAY_INV_D_ID")
      Call .SetValue(TCOL.C_PAY_DATE, "PAY_DATE")
      Call .SetValue(TCOL.C_PAY_DOC_NO, "PAY_DOC_NO")
      Call .SetValue(TCOL.C_PAY_DESC, "PAY_DESC")
      Call .SetValue(TCOL.C_PAY_QTY, "PAY_QTY")
      Call .SetValue(TCOL.C_UNIT_PRICE, "UNIT_PRICE")
      
      For i = 0 To RowCount - 1
      
         pData(TCOL.C_INV_ID) = .GetValue(TCOL.C_INV_ID)
         pData(TCOL.C_ORG_ID) = .GetValue(TCOL.C_ORG_ID)
         pData(TCOL.C_ORG_CODE) = .GetValue(TCOL.C_ORG_CODE)
         pData(TCOL.C_ORG_SUBCODE) = .GetValue(TCOL.C_ORG_SUBCODE)
         pData(TCOL.C_ORG_NAME) = .GetValue(TCOL.C_ORG_NAME)
         pData(TCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_ID)
         pData(TCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(TCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(TCOL.C_OFFICE_MAT_ID) = .GetValue(TCOL.C_OFFICE_MAT_ID)
         pData(TCOL.C_OFFICE_MAT_CODE) = .GetValue(TCOL.C_OFFICE_MAT_CODE)
         pData(TCOL.C_OFFICE_MAT_NAME) = .GetValue(TCOL.C_OFFICE_MAT_NAME)
         pData(TCOL.C_UNIT_ID) = .GetValue(TCOL.C_UNIT_ID)
         pData(TCOL.C_UNIT_CODE) = .GetValue(TCOL.C_UNIT_CODE)
         pData(TCOL.C_UNIT_SHORT_NAME) = .GetValue(TCOL.C_UNIT_SHORT_NAME)
         pData(TCOL.C_REC_INV_D_ID) = .GetValue(TCOL.C_REC_INV_D_ID)
         pData(TCOL.C_REC_DATE) = .GetValue(TCOL.C_REC_DATE)
         pData(TCOL.C_REC_DOC_NO) = .GetValue(TCOL.C_REC_DOC_NO)
         pData(TCOL.C_REC_DESC) = .GetValue(TCOL.C_REC_DESC)
         pData(TCOL.C_REC_QTY) = .GetValue(TCOL.C_REC_QTY)
         pData(TCOL.C_PAY_INV_D_ID) = .GetValue(TCOL.C_PAY_INV_D_ID)
         pData(TCOL.C_PAY_DATE) = .GetValue(TCOL.C_PAY_DATE)
         pData(TCOL.C_PAY_DOC_NO) = .GetValue(TCOL.C_PAY_DOC_NO)
         pData(TCOL.C_PAY_DESC) = .GetValue(TCOL.C_PAY_DESC)
         pData(TCOL.C_PAY_QTY) = .GetValue(TCOL.C_PAY_QTY)
         pData(TCOL.C_UNIT_PRICE) = .GetValue(TCOL.C_UNIT_PRICE)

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

   Call PrintHeaderGlobal(mVSP, "รายงานรายละเอียดรายการรับรายการจ่ายและจำนวนคงเหลือ", "ของวัสดุสำนักงาน", "")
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
         
         Call .AddTable_MAdj(CONST_CONDITION_FORMAT, "เงื่อนไข : |" & mCondition, mcol(), "|0.90|")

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

         strFormat = "^7|^7|^11|^13|^5|^7|^8|^6|^7|^8|^6|^7|^8;"
         strprint = "ศูนย์เครื่องจักรกล|ประเภทวัสดุ" & vbCrLf & "สำนักงาน|หมายเลชวัสดุ" & vbCrLf & "สำนักงาน|" & _
                    "ชื่อวัสดุ" & vbCrLf & "สำนักงาน|หน่วยนับ|วันที่รับ|เลขที่เอกสาร|จำนวนรับ|วันที่จ่าย|เลขที่เอกสาร|" & _
                    "จำนวนจ่าย|ยอดคงเหลือ|ราคาต่อหน่วย"
      
         Call .AddTable_MAdj(strFormat, strprint, mcol(), "||0.80|0.80|||0.80|||0.80|||")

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
Dim RemainQty As Long

Dim i As Long

   With mVSP

      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .Orientation = orLandscape
      .TableBorder = tbAll
   
      Call GetData(pErrCode)
   
      RecordCount = mcArray.ItemCount
      
      .StartDoc
      
      mFlagLastPage = False
      
         For i = 0 To RecordCount - 1
         
            RemainQty = val(mcArray(i + 1, TCOL.C_REC_QTY)) - val(mcArray(i + 1, TCOL.C_PAY_QTY))
         
            strFormat = "^7|<7|<11|<13|<5|^7|<8|>6|^7|<8|>6|>7|>8;"
            strprint = "" & mcArray(i + 1, TCOL.C_ORG_CODE) & "-" & mcArray(i + 1, TCOL.C_ORG_SUBCODE) & _
                       "|" & mcArray(i + 1, TCOL.C_OFFICE_MAT_TYPE_NAME) & _
                       "|" & mcArray(i + 1, TCOL.C_OFFICE_MAT_CODE) & _
                       "|" & mcArray(i + 1, TCOL.C_OFFICE_MAT_NAME) & _
                       "|" & mcArray(i + 1, TCOL.C_UNIT_SHORT_NAME) & _
                       "|" & ThaiDate(mcArray(i + 1, TCOL.C_REC_DATE)) & _
                       "|" & mcArray(i + 1, TCOL.C_REC_DOC_NO) & _
                       "|" & Format_Number(mcArray(i + 1, TCOL.C_REC_QTY), 0) & _
                       "|" & ThaiDate(mcArray(i + 1, TCOL.C_PAY_DATE)) & _
                       "|" & mcArray(i + 1, TCOL.C_PAY_DOC_NO) & _
                       "|" & Format_Number(mcArray(i + 1, TCOL.C_PAY_QTY), 0) & _
                       "|" & Format_Number(RemainQty, 0) & _
                       "|" & Format_Number(mcArray(i + 1, TCOL.C_UNIT_PRICE))
         
         Call .AddTable_MAdj(strFormat, strprint, mcol(), "0.90|0.825|0.875|0.875|||0.875|||0.875|||")
            
         Next i

      mFlagLastPage = True
      
      .EndDoc
   
   End With
   
   Call PrintOverlayPageNo(mVSP, , 820) 'Only for EMSRA04
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
