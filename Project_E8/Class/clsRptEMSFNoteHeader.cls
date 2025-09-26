VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFNoteHeader"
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
Private Const MODULE_NAME As String = "clsRptEMSFNoteHeader"
Private Const FRMT_ENDPAGE = ">5|^20|<7|>7|^22|<7|>7|^20|<5" & VSP_NEW_LINE
Private Const FRMT_RPT_NOTE_HEADER = ">5|^5|^5|^1|^9|^5|^5|^5|^5|^5|>5|>5|<5|^5|^5|>5|^5|<5|^5|^5" & VSP_NEW_LINE
Private Const FRMT_RPT_NOTE_HEADER_GAURDA = ">5|^5|^5|^5|^5|^5|^5|^5|^5|^5|>5|>5|<5|^5|^5|>5|^5|<5|^5|^5" & VSP_NEW_LINE
Private Const CONST_OPTION = "1"
Private Const CONST_ADJ_Y = 100
Private mAgrd As CgrdArray
Private Const c_MB_Footer = 700
Private Const c_MB_Data = 3500
Private doc_no As String
Private doc_date As String
Private doh_no As String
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
Private sDataNoteHeader As clsNoteHeader
Private sDataPayOut As clsPayOut

Public Property Set SetNoteHeader(value As clsNoteHeader)
   Set sDataNoteHeader = value
End Property

Public Property Set SetPayOut(value As clsPayOut)
   Set sDataPayOut = value
End Property

Public Sub Initialize()
On Error GoTo ErrHandle
   Set sDataNoteHeader = New clsNoteHeader
   Set sDataPayOut = New clsPayOut
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Initialize")
   Err.Raise gErrhandler.LastErrNo, "Initialize", gErrhandler.LastErrMsg
End Sub

Public Property Let C_FORM_NUMBER(pValue As String)
   m_FORM_NUMBER = pValue
End Property

Public Property Let C_THAI_NUMBER(bThaiNumber As Boolean)
   m_THAI_NUMBER = bThaiNumber
End Property

Public Property Set SetVsp(ByRef RHS As SVSP)
   Set mVSP = RHS
End Property


Public Property Let ReportName(pValue As String)
   mReportName = pValue
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   Set mAgrd = New CgrdArray
   Call mAgrd.init(C_COLUMN)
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

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Public Sub PrintHeadReport()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tmpstr As String
Dim FullDate As String

   If sDataNoteHeader Is Nothing Then GoTo BEFORE_EXIT
   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   
'***********************************
   mVSP.ThaiNumber = m_THAI_NUMBER
'***********************************

   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   mVSP.TableBorder = tbNone
   mVSP.FontBold = False
   mVSP.FontSize = 12
   
   Call mVSP.StartTable
   tmpstr = "|||||||||||||||||||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   
   Call mVSP.TableCell(3, tcColSpan, 3, 2)
   Call mVSP.TableCell(3, tcColSpan, 4, 2)
   Call mVSP.TableCell(3, tcColSpan, 5, 2)
'
   Call mVSP.TableCell(12, tcColSpan, 4, 5)
'
   Call mVSP.TableCell(3, tcColSpan, 6, 2)
   Call mVSP.TableCell(7, tcColSpan, 6, 5)
'
   Call mVSP.TableCell(3, tcColSpan, 6, 13)
   Call mVSP.TableCell(2, tcColSpan, 6, 16)
   Call mVSP.TableCell(3, tcColSpan, 6, 18)
'
   Call mVSP.TableCell(8, tcColSpan, 7, 3)
   Call mVSP.TableCell(8, tcColSpan, 7, 13)
'
   Call mVSP.TableCell(18, tcColSpan, 8, 3)
'
   Call mVSP.TableCell(3, tcRowSpan, 3, 2)
   Call mVSP.TableCell(3, tcRowSpan, 3, 3)
   Call mVSP.TableCell(3, tcRowSpan, 3, 4)

   Call mVSP.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 1150, 1200, 1300, 1300)
   Call mVSP.TableCell("บันทึกข้อความ", tcText, 4, 5)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 4, 5)
   Call mVSP.TableCell("24", tcFontSize, 4, 5)
   Call mVSP.TableCell(True, tcFontBold, 4, 5)

   Call mVSP.TableCell("ส่วนราชการ", tcText, 6, 2)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 6, 2)
   Call mVSP.TableCell("14", tcFontSize, 6, 2)
   Call mVSP.TableCell(True, tcFontBold, 6, 2)
   Call mVSP.TableCell(taLeftTop, tcColAlign, 6, 2)

   If sDataNoteHeader.OrgName <> "" Then
      Call mVSP.TableCell(sDataNoteHeader.OrgName, tcText, 6, 5)
      Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 6, 5)
      Call mVSP.TableCell("14", tcFontSize, 6, 5)
      Call mVSP.TableCell(False, tcFontBold, 6, 5)
      Call mVSP.TableCell(taLeftTop, tcAlign, 6, 5)
   End If
'
   Call mVSP.TableCell("โทร.", tcText, 6, 12)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 6, 12)
   Call mVSP.TableCell("14", tcFontSize, 6, 12)
   Call mVSP.TableCell(True, tcFontBold, 6, 12)
'
   If sDataNoteHeader.OrgTel <> "" Then
         Call mVSP.TableCell(sDataNoteHeader.OrgTel, tcText, 6, 13)
         Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 6, 13)
         Call mVSP.TableCell("14", tcFontSize, 6, 13)
         Call mVSP.TableCell(False, tcFontBold, 6, 13)
         Call mVSP.TableCell(taLeftTop, tcAlign, 6, 13)
   End If
'
   If sDataNoteHeader.OrgFax <> "" Then
         Call mVSP.TableCell("โทรสาร.", tcText, 6, 16)
         Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 6, 16)
         Call mVSP.TableCell("14", tcFontSize, 6, 16)
         Call mVSP.TableCell(True, tcFontBold, 6, 16)

         Call mVSP.TableCell(sDataNoteHeader.OrgFax, tcText, 6, 18)
         Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 6, 18)
         Call mVSP.TableCell("14", tcFontSize, 6, 18)
         Call mVSP.TableCell(False, tcFontBold, 6, 18)
         Call mVSP.TableCell(taLeftTop, tcAlign, 6, 18)
   End If
'
   Call mVSP.TableCell("ที่", tcText, 7, 2)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 7, 2)
   Call mVSP.TableCell("14", tcFontSize, 7, 2)
   Call mVSP.TableCell(True, tcFontBold, 7, 2)
   Call mVSP.TableCell(taLeftTop, tcAlign, 7, 2)

   Call mVSP.TableCell(sDataNoteHeader.DocNo, tcText, 7, 3)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 7, 3)
   Call mVSP.TableCell("14", tcFontSize, 7, 3)
   Call mVSP.TableCell(False, tcFontBold, 7, 3)
   Call mVSP.TableCell(taLeftTop, tcColAlign, 7, 3)

   Call mVSP.TableCell("วันที่", tcText, 7, 12)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 7, 12)
   Call mVSP.TableCell("14", tcFontSize, 7, 12)
   Call mVSP.TableCell(True, tcFontBold, 7, 12)
   
   If sDataNoteHeader.DocDate <> "" Then
      FullDate = modDate.CInternalToThaiLongDate(modDate.CThaiShortDate_InternalDate(sDataNoteHeader.DocDate, True))
   End If
   
   Call mVSP.TableCell(FullDate, tcText, 7, 13)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 7, 13)
   Call mVSP.TableCell("14", tcFontSize, 7, 13)
   Call mVSP.TableCell(False, tcFontBold, 7, 13)
   Call mVSP.TableCell(taLeftTop, tcAlign, 7, 13)
   
   Call mVSP.TableCell("เรื่อง", tcText, 8, 2)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 8, 2)
   Call mVSP.TableCell("14", tcFontSize, 8, 2)
   Call mVSP.TableCell(True, tcFontBold, 8, 2)
   Call mVSP.TableCell(taLeftTop, tcAlign, 8, 2)
'
   Call mVSP.TableCell(sDataNoteHeader.Subject, tcText, 8, 3)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 8, 3)
   Call mVSP.TableCell("14", tcFontSize, 8, 3)
   Call mVSP.TableCell(False, tcFontBold, 8, 3)
   Call mVSP.TableCell(taLeftTop, tcColAlign, 8, 3)
   Call mVSP.TableCell(taLeftTop, tcAlign, 7, 13)
   Call mVSP.EndTable
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_RPT_NOTE_HEADER, 2, 19)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadReport", gErrhandler.LastErrMsg
End Sub

Public Sub PrintHeadReportGarudaCenter()
   On Error GoTo ErrHandle
   Dim fb As Boolean
   Dim fz As Long
   Dim tb As Long
   Dim pw As Long
   Dim y1 As Long
   Dim tmpstr As String
   If sDataNoteHeader Is Nothing Then GoTo BEFORE_EXIT
   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   mVSP.TableBorder = tbNone
   mVSP.FontBold = False
   mVSP.FontSize = 12
   Call mVSP.StartTable
   tmpstr = "|||||||||||||||||||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.AddTable(FRMT_RPT_NOTE_HEADER, "", tmpstr, mCol())
   Call mVSP.TableCell(20, tcColSpan, 10, 1)
   Call mVSP.TableCell(20, tcColSpan, 12, 1)
   Call mVSP.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, 1350, 1600, 1900)
   Call mVSP.TableCell("ประกาศกรมทางหลวง", tcText, 10, 1)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 10, 1)
   Call mVSP.TableCell("18", tcFontSize, 10, 1)
   Call mVSP.TableCell(True, tcFontBold, 10, 1)
   Call mVSP.TableCell(taCenterMiddle, tcAlign, 10, 1)
   Call mVSP.TableCell(sDataPayOut.Inform, tcText, 12, 1)
   Call mVSP.TableCell(G_FONTNAMETOP, tcFont, 12, 1)
   Call mVSP.TableCell("16", tcFontSize, 12, 1)
   Call mVSP.TableCell(False, tcFontBold, 12, 1)
   Call mVSP.TableCell(taCenterMiddle, tcAlign, 12, 1)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = 4515
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_RPT_NOTE_HEADER, 7, 14)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   Call mVSP.EndTable
   mVSP.penStyle = psSolid
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_RPT_NOTE_HEADER_GAURDA, 4, 17)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadReport", gErrhandler.LastErrMsg
End Sub

