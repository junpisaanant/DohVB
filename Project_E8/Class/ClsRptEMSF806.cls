VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF806"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Long
Private Const MODULE_NAME As String = "clsRptEMSF804"
Private Const FRMT_INFORM = ">5|<5|<90" & VSP_NEW_LINE
Private Const FRMT_GOV_INFORM = "^>5|13|<82" & VSP_NEW_LINE
Private Const FRMT_DETAIL = "^>5|<90|<5" & VSP_NEW_LINE
Private Const FRMT_INSIGN = ">5|^45|>8|^32|^10" & VSP_NEW_LINE

Private Const CONST_OPTION = "1"
Private Const CONST_ADJ_Y = 100
Private mAGrd As CgrdArray

Private Const c_MB_Footer = 700
Private Const c_MB_Data = 3500
Private doc_no As String
Private DOC_DATE As String
Private DOH_NO As String
Private TRANS_ORG As String
Private TRANS_NAME As String
Private REC_ORG As String
Private REC_NAME As String

Private PAYMENT_PERIOD As String

Private Const C_COLUMN = 12

Private m_DOC_NO As String
Private m_FORM_NUMBER As String
Private m_SERVICE_OPTION As String
Private lngAllpage As Long
Private lngmodpage As Long
Private Const Totalrow_per_Page = 10
Private sDataEQBefDisposal As clsEQBefDisposal
Private sDataNoteHeader As clsNoteHeader
Private rptNoteHeader As clsRptEMSFNoteHeader

Private m_THAI_NUMBER As Boolean

Public Property Set SetEQBefDisposal(value As clsEQBefDisposal)
   Set sDataEQBefDisposal = value
End Property

Public Property Set SetNoteHeader(value As clsNoteHeader)
   Set sDataNoteHeader = value
End Property

Public Property Let C_FORM_NUMBER(pValue As String)
   m_FORM_NUMBER = pValue
End Property

Public Property Let C_DOC_NO(pValue As String)
   m_DOC_NO = pValue
End Property

Public Property Let c_SERVICE_OPTION(pValue As String)
   m_SERVICE_OPTION = pValue
End Property

Public Property Set SetVsp(RHS As SVSP)
   Set mVSP = RHS
End Property

Public Property Get GetVSP() As SVSP
   Set GetVSP = mVSP
End Property

Public Property Let ReportName(pValue As String)
   mReportName = pValue
End Property

Public Property Let C_THAI_NUMBER(bThaiNumber As Boolean)
   m_THAI_NUMBER = bThaiNumber
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   Set sDataEQBefDisposal = New clsEQBefDisposal
   Set sDataNoteHeader = New clsNoteHeader
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Set mAGrd = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Call PrintHeadReport
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeadReport()
   On Error GoTo ErrHandle
   Dim fb As Boolean
   Dim fz As Long
   Dim tb As Long
   Dim pw As Long
   
   Set rptNoteHeader = New clsRptEMSFNoteHeader
   rptNoteHeader.C_FORM_NUMBER = "EMSS806"
   rptNoteHeader.C_THAI_NUMBER = m_THAI_NUMBER
   
   Set rptNoteHeader.SetVsp = mVSP
   rptNoteHeader.Initialize
   Set rptNoteHeader.SetNoteHeader = sDataNoteHeader
   rptNoteHeader.PrintHeadReport
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadReport", gErrhandler.LastErrMsg
End Sub

Public Function ShowData() As Boolean
   On Error GoTo ErrHandle
   Dim recordCount As Long
   Dim NowTypeId As Long
   Dim NextTypeId As Long
   Dim tmpstr As String
   Dim lngTemp As Long
   Dim i As Long
   Dim n As Long
   Dim sum As Double
   Dim lDetailCount As Long
   Dim FRMT_DATA As String
   
'**********************************
   mVSP.ThaiNumber = m_THAI_NUMBER
'**********************************

   mVSP.Orientation = orPortrait
   mVSP.FontName = G_FONTNAMETOP
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = c_MB_Data
   mVSP.MarginTop = 600
   mVSP.FontSize = 14
   mVSP.TableBorder = tbNone
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.AutoRTF = False

   If sDataEQBefDisposal Is Nothing Then GoTo BEFORE_EXIT
   If sDataNoteHeader Is Nothing Then GoTo BEFORE_EXIT
   mVSP.StartDoc (True)

   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
   mVSP.FontSize = 14
   tmpstr = "|เรียน|" & Trim(sDataEQBefDisposal.NOTE_INFORM) & " " & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_INFORM, "", tmpstr, mCol())

   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
   tmpstr = "|" & vbTab & "      ตามอนุมัติ " & Trim(sDataEQBefDisposal.NOTE_APPR_DESC)
   tmpstr = tmpstr & " ลงวันที่ " & sDataEQBefDisposal.NOTE_APPR_DATE
   tmpstr = tmpstr & " อนุมัติดำเนินการ" & Trim(sDataEQBefDisposal.NOTE_APPR_PROC_DESC)
   tmpstr = tmpstr & " จำนวน " & sDataEQBefDisposal.NOTE_APPR_PROC_AMT & "รายการ (โดยวิธีตกลงราคา) นั้น"
   tmpstr = tmpstr & " คณะกรรมการประเมินราคาขั้นต่ำ ได้ประเมินราคาขั้นต่ำ จำนวน " & sDataEQBefDisposal.NOTE_APPR_PROC_AMT & " รายการ"
   tmpstr = tmpstr & " เป็นเงิน " & sDataEQBefDisposal.NOTE_COST_AMT & " บาท (" & sDataEQBefDisposal.NOTE_COST_AMT_TH & ") "
   tmpstr = tmpstr & "ปรากฏว่า " & sDataEQBefDisposal.NOTE_BIDDER_NAME
   tmpstr = tmpstr & "  อยู่บ้านเลขที่ " & sDataEQBefDisposal.NOTE_BIDDER_NO
   tmpstr = tmpstr & "  หมู่ " & sDataEQBefDisposal.NOTE_BIDDER_MOO
   tmpstr = tmpstr & "  ถนน " & sDataEQBefDisposal.NOTE_BIDDER_ROAD
   tmpstr = tmpstr & "  ตำบล " & sDataEQBefDisposal.NOTE_BIDDER_TUMBON
   tmpstr = tmpstr & "  อำเภอ " & sDataEQBefDisposal.NOTE_BIDDER_AMPHUR
   tmpstr = tmpstr & " จังหวัด " & sDataEQBefDisposal.NOTE_BIDDER_PROVINCE
   tmpstr = tmpstr & "  เป็นผู้เสนอราคา " & sDataEQBefDisposal.NOTE_BIDDER_PRICE & " บาท ("
   tmpstr = tmpstr & sDataEQBefDisposal.NOTE_BIDDER_PRICE_TH
'   tmpstr = tmpstr + ") สูงกว่าราคาประเมินขั้นต่ำที่ตั้งไว้ "
   tmpstr = tmpstr & ") " & sDataEQBefDisposal.NOTE_COST_DIFF
   tmpstr = tmpstr & sDataEQBefDisposal.NOTE_COST_STATE & "|" & VSP_NEW_LINE
'   mVSP.TableBorder = tbAll
   Call mVSP.AddTable_MAdj(FRMT_DETAIL, tmpstr, mCol(), "|0.925|")
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
   tmpstr = "||จึงเรียนมาเพื่อโปรดทราบและพิจารณาอนุมัติ" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   

   tmpstr = "|||" & Trim(sDataEQBefDisposal.SIGN_NAME) & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_INSIGN, "", tmpstr, mCol())
   
   tmpstr = "|||" & Trim(sDataEQBefDisposal.SIGN_POS) & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_INSIGN, "", tmpstr, mCol())

   mVSP.EndDoc
   ShowData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function

