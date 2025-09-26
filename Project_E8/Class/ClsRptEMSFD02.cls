VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSFD02"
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
Private Const MODULE_NAME As String = "clsRptEMSFD02"
Private Const FRMT_RPT_803 = ">5|^5|^5|^5|^5|^5|^5|^5|^5|^5|>5|>5|<5|^5|^5|>5|^5|<5|^5|^5" & VSP_NEW_LINE
Private Const FRMT_INFORM = ">5|<5|<90" & VSP_NEW_LINE
Private Const FRMT_RESULT = ">5|^13|<29|<53" & VSP_NEW_LINE
Private Const FRMT_FIND = ">5|<95" & VSP_NEW_LINE
Private Const FRMT_AMOUNT = ">5|<7|>15|^5|<32|<30|<6" & VSP_NEW_LINE
Private Const FRMT_GOV_INFORM = "^>5|13|<82" & VSP_NEW_LINE
Private Const FRMT_COMITTE = ">5|^13|<3|<30|<49" & VSP_NEW_LINE
Private Const FRMT_INSIGN = ">5|^42|>13|^31|<9" & VSP_NEW_LINE

Private Const CONST_OPTION = "1"
Private Const CONST_ADJ_Y = 100
Private mAgrd As CgrdArray

Private Const c_MB_Footer = 700
Private Const c_MB_Data = 3500
Private DOC_NO As String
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
Private m_THAI_NUMBER As Boolean
Private lngAllpage As Long
Private lngmodpage As Long
Private Const Totalrow_per_Page = 10
Private sDataCommitte As clsCommitte
Private sDataNoteHeader As clsNoteHeader
Private rptNoteHeader As clsRptEMSFNoteHeader

Public Property Set SetCommitte(value As clsCommitte)
   Set sDataCommitte = value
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
   Set sDataCommitte = New clsCommitte
   Set sDataNoteHeader = New clsNoteHeader
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Set mAgrd = Nothing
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
   rptNoteHeader.C_FORM_NUMBER = "EMSS803"
   rptNoteHeader.C_THAI_NUMBER = m_THAI_NUMBER
   
   mVSP.FontSize = 16
   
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
   Dim y1 As Long
   Dim sum As Double
   Dim lDetailCount As Long
   Dim FRMT_DATA As String
   
   Dim FRMT_SINGLE_COL_DATA As String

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

   If sDataCommitte Is Nothing Then GoTo BEFORE_EXIT
   If sDataNoteHeader Is Nothing Then GoTo BEFORE_EXIT
   mVSP.StartDoc (True)
   
'**********************************
   mVSP.ThaiNumber = m_THAI_NUMBER
'**********************************

   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
   mVSP.FontSize = 16
   tmpstr = "|เรียน" & vbTab & Trim(sDataCommitte.Inform) & " " & VSP_NEW_LINE
   Call mVSP.AddTable(">5|<90" & VSP_NEW_LINE, "", tmpstr, mCol())
   
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   Call mVSP.FreeLine
   
   FRMT_SINGLE_COL_DATA = "^5|<90|^5" & VSP_NEW_LINE
   tmpstr = "|" & vbTab & "จากผลการตรวจสอบของคณะกรรมการ " & Trim(sDataCommitte.result) & "  พบว่า " & Trim(sDataCommitte.Find) & _
   "  จำนวน " & Format_Number(Trim(sDataCommitte.Quantity), 0, True) & _
   " รายการ  ตาม " & Trim(sDataCommitte.CommitteTypeName) & "  เลขที่ " & Trim(sDataCommitte.DocNo) & " (แนบ) " & VSP_NEW_LINE
   Call mVSP.AddTable("^5|<95" & VSP_NEW_LINE, "", tmpstr, mCol())
'   tmpstr = "||จากผลการตรวจสอบของคณะกรรมการ|" & Trim(sDataCommitte.Result) & " ;"
'   Call mVSP.AddTable(FRMT_RESULT, "", tmpstr, mCol())
'
'   tmpstr = "|พบว่า " & Trim(sDataCommitte.Find) & " ;"
'   Call mVSP.AddTable(FRMT_FIND, "", tmpstr, mCol())
'
'   tmpstr = "|จำนวน|" & Format_Number(Trim(sDataCommitte.Quantity), 0, True) & " รายการ|ตาม|" & Trim(sDataCommitte.CommitteTypeName) & "|เลขที่ " & Trim(sDataCommitte.DocNo) & "|(แนบ);"
'   Call mVSP.AddTable(FRMT_AMOUNT, "", tmpstr, mCol())
   
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   Call mVSP.FreeLine
   
   tmpstr = "|" & vbTab & "จึงขออนุมัติผู้มีรายชื่อดังต่อไปนี้เป็นคณะกรรมการสอบหาข้อเท็จจริง|" & VSP_NEW_LINE
   Call mVSP.AddTable("^5|<90|^5" & VSP_NEW_LINE, "", tmpstr, mCol())
   
   tmpstr = "|" & vbTab & "1." & Space(3) & Trim(sDataCommitte.ComName1) & "|" & vbTab & "ประธานคณะกรรมการสอบหาข้อเท็จจริง|" & VSP_NEW_LINE
   Call mVSP.AddTable("^5|<45|<45|^5" & VSP_NEW_LINE, "", tmpstr, mCol())
   
   tmpstr = "|" & vbTab & "2." & Space(3) & Trim(sDataCommitte.ComName2) & "|" & vbTab & "กรรมการสอบหาข้อเท็จจริง|" & VSP_NEW_LINE
   Call mVSP.AddTable("^5|<45|<45|^5" & VSP_NEW_LINE, "", tmpstr, mCol())
   
   tmpstr = "|" & vbTab & "3." & Space(3) & Trim(sDataCommitte.ComName3) & "|" & vbTab & "กรรมการสอบหาข้อเท็จจริง|" & VSP_NEW_LINE
   Call mVSP.AddTable("^5|<45|<45|^5" & VSP_NEW_LINE, "", tmpstr, mCol())
   
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
'
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   Call mVSP.FreeLine
   
   tmpstr = "|" & vbTab & "จึงเรียนมาเพื่อโปรดพิจารณาอนุมัติ|" & VSP_NEW_LINE
   Call mVSP.AddTable("^5|<90|^5" & VSP_NEW_LINE, "", tmpstr, mCol())
   
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
'
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
'
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   Call mVSP.FreeLine
   Call mVSP.FreeLine
   Call mVSP.FreeLine
   
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   tmpstr = "||ลงชื่อ||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_INSIGN, "", tmpstr, mCol())
   
   If Trim(sDataCommitte.SignName) <> "" Then
      tmpstr = "|||( " & Trim(sDataCommitte.SignName) & " )|" & VSP_NEW_LINE
   Else
      tmpstr = "||||" & VSP_NEW_LINE
   End If
   Call mVSP.AddTable(FRMT_INSIGN, "", tmpstr, mCol())
'   mVSP.penStyle = psDot
'   y1 = mVSP.currentY
'   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
'   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_INSIGN, 4, 4)
'   mVSP.currentY = y1
'   mVSP.penStyle = psSolid
   
   tmpstr = "||ตำแหน่ง|" & Trim(sDataCommitte.SignPos) & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_INSIGN, "", tmpstr, mCol())
'   mVSP.penStyle = psDot
'   y1 = mVSP.currentY
'   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
'   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_INSIGN, 4, 4)
'   mVSP.currentY = y1
'   mVSP.penStyle = psSolid
   
   mVSP.EndDoc
   ShowData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function


