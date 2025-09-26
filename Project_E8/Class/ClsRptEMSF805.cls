VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF805"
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
Private Const MODULE_NAME As String = "clsRptEMSF805"
Private Const FRMT_DETAIL = "^5|<90|<5" & VSP_NEW_LINE
Private Const FRMT_PAGE2 = "^5|^90|<5" & VSP_NEW_LINE
Private Const FRMT_SIGN = "^5|>33|^24|<33|<5" & VSP_NEW_LINE
Private Const FRMT_NOTE_AT = "^5|>55|^35|<5" & VSP_NEW_LINE
Private Const FRMT_NOTE_DATE = "^5|>59|^4|^6|^10|<5|<6|<5" & VSP_NEW_LINE
Private Const FRMT_BIDER_NAME = "^5|>13|^26|>9|^8|>5|^4|>5|^20|<5" & VSP_NEW_LINE
Private Const FRMT_BIDER_TUMBON = "^5|<10|^18|^10|^21|^8|^23|<5" & VSP_NEW_LINE
Private Const FRMT_BIDER_CARD = ">5|<22|^30|^16|^22|<5" & VSP_NEW_LINE
Private Const FRMT_BIDER_CARD_END = "^5|<11|^15|<64|<5" & VSP_NEW_LINE
Private Const FRMT_7 = "^5|<54|^31|<5|<5" & VSP_NEW_LINE
Private Const FRMT_7_1 = "^5|<9|^76|<5|<5" & VSP_NEW_LINE
Private Const FRMT_7_2 = "^5|<90|<5" & VSP_NEW_LINE

Private Const FRMT_AMT1 = "^5|<47|^38|^5|<5" & VSP_NEW_LINE
Private Const FRMT_AMT2 = "^5|<52|^33|^5|<5" & VSP_NEW_LINE
Private Const FRMT_AMT3 = "^5|<56|^29|^5|<5" & VSP_NEW_LINE

Private Const FRMT_AMT_TH = "^5|<9|^76|<5|<5" & VSP_NEW_LINE

Private Const CONST_OPTION = "1"
Private Const CONST_ADJ_Y = 100
Private mAGrd As CgrdArray

Private Const c_MB_Footer = 150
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
Private sDataDisposal As clsDisposal
Private rptNoteHeader As clsRptEMSFNoteHeader

Public Property Set SetNoteHeader(value As clsDisposal)
   Set sDataDisposal = value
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

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   Set sDataDisposal = New clsDisposal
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
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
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
   Dim y2 As Long
   Dim sum As Double
   Dim lDetailCount As Long
   Dim FRMT_DATA As String
   Dim TmpMoney As String
   Dim TmpFRMT_AMT2 As String
   Dim TmpFRMT_AMT3 As String

   mVSP.Orientation = orPortrait
   mVSP.FontName = G_FONTNAMETOP
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = 600
   mVSP.MarginTop = 600
   mVSP.FontSize = 16
   mVSP.FontBold = True
   mVSP.TableBorder = tbNone
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.AutoRTF = False

   If sDataDisposal Is Nothing Then GoTo BEFORE_EXIT
   mVSP.StartDoc (True)
   
'   Call PrintHeadReport
   '''''''' ################################################
'   mVSP.TableBorder = tbAll
   '''''''' ################################################

   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "|บันทึกหลักฐานข้อตกลงซื้อสิ่งของจากการขายทอดตลาด|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   mVSP.FontSize = 14
   mVSP.FontBold = False
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "|เขียนที่|" & sDataDisposal.NOTE_AT & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_NOTE_AT, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_NOTE_AT, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid

   tmpstr = "|วันที่|" & sDataDisposal.NOTE_DAY & "|เดือน|" & sDataDisposal.NOTE_MONTH & "|พ.ศ|" & sDataDisposal.NOTE_YEAR & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_NOTE_DATE, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_NOTE_DATE, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_NOTE_DATE, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_NOTE_DATE, 7, 7)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "|ข้าพเจ้า|" & sDataDisposal.BIDER_NAME & "|บ้านเลขที่|" & sDataDisposal.BIDER_NO & "|หมู่|" & sDataDisposal.BIDER_MOO & "|ถนน|" & sDataDisposal.BIDER_ROAD & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_BIDER_NAME, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_NAME, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_NAME, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_NAME, 7, 7)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_NAME, 9, 9)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "|ตำบล/แขวง|" & sDataDisposal.BIDER_TUMBON & "|อำเภอ/เขต|" & sDataDisposal.BIDER_AMPHUR & "|จังหวัด|" & sDataDisposal.BIDER_PROVINCE & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_BIDER_TUMBON, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_TUMBON, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_TUMBON, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_TUMBON, 7, 7)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   If sDataDisposal.BIDER_CARD_ID <> "" Then
      sDataDisposal.BIDER_CARD_ID = FormatCardId(sDataDisposal.BIDER_CARD_ID)
   End If
   tmpstr = "|บัตรประจำตัวประชาชนเลขที่|" & sDataDisposal.BIDER_CARD_ID & "|ออกบัตรให้เมื่อวันที่|" & sDataDisposal.BIDER_CARD_ID_DATE & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_BIDER_CARD, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_CARD, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_CARD, 5, 5)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "|หมดอายุวันที่|" & sDataDisposal.BIDER_CARD_ID_EX_DATE & "|(กรณีเป็นนิติบุคคลให้ระบุหนังสือรับรองการจดทะเบียน และ/หรือหนังสือมอบอำนาจด้วย)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_BIDER_CARD_END, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_BIDER_CARD_END, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "|เป็นผู้ชนะการประมูลขายขอทำบันทึกการตกลงซื้อกับทางกรมทางหลวงไว้เป็นหลักฐานสำคัญดังนี้|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "|            1. ข้าพเจ้าได้จ่ายเงินเป็นค่าซื้อของทั้งหมดทันที เป็นเงิน|" & Trim(sDataDisposal.AMT1) & " |บาท|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_AMT1, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_AMT1, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "|(ตัวหนังสือ|" & sDataDisposal.AMT1_TH & "|)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_AMT_TH, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_AMT_TH, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
       
   TmpMoney = Strings.right$(sDataDisposal.PERCENT, 2)
   If TmpMoney = "00" Then
      TmpMoney = Strings.left$(sDataDisposal.PERCENT, Len(sDataDisposal.PERCENT) - 3)
      TmpFRMT_AMT2 = "^5|<50|^34|^5|<5" & VSP_NEW_LINE
      TmpFRMT_AMT3 = "^5|<54|^31|^5|<5" & VSP_NEW_LINE
   Else
      TmpMoney = sDataDisposal.PERCENT
      TmpFRMT_AMT2 = FRMT_AMT2
      TmpFRMT_AMT3 = FRMT_AMT3
   End If
   tmpstr = "|            2. ข้าพเจ้าได้วางเงินมัดจำทันทีจำนวน (ร้อยละ " & TmpMoney & ") เป็นเงิน|" & Trim(sDataDisposal.AMT2) & " |บาท|" & VSP_NEW_LINE
   Call mVSP.AddTable(TmpFRMT_AMT2, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), TmpFRMT_AMT2, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid

   tmpstr = "|(ตัวหนังสือ|" & sDataDisposal.AMT2_TH & "|)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_AMT_TH, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_AMT_TH, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
    
   tmpstr = "|            3. กรณีวางเงินมัดจำร้อยละ " & TmpMoney & " ตามข้อ 2 เงินที่ค่างชำระ เป็นเงิน|" & Trim(sDataDisposal.AMT3) & " |บาท|" & VSP_NEW_LINE
   Call mVSP.AddTable(TmpFRMT_AMT3, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), TmpFRMT_AMT3, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "|(ตัวหนังสือ|" & sDataDisposal.AMT3_TH & "|)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_AMT_TH, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_AMT_TH, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   
   tmpstr = "|ข้าพเจ้าจะนำมาชำระให้ครบถ้วนภายใน 7 วันทำการ นับแต่วันทำข้อตกลงฉบับนี้ " & vbCrLf
   tmpstr = tmpstr + "            4. หากครบกำหนดเวลาตามข้อ 3 แล้วไม่นำเงินมาชำระ ข้าพเจ้ายินยอมให้กรมทางหลวงริบเงินตาม" & vbCrLf
   tmpstr = tmpstr + "ข้อ 2 และเงินที่วางเป็นหลักประกันโดยจะไม่เรียกร้องสิทธิและค่าเสียหายใด ๆ ทั้งสิ้น" & vbCrLf
   tmpstr = tmpstr + "            5. หากข้าพเจ้าไม่มาชำระเงินครบถ้วนตามกำหนด และกรมทางหลวงทำการขายทอดตลาดใหม่ราคา" & vbCrLf
   tmpstr = tmpstr + "ต่ำกว่าที่ข้าพเจ้าเสนอราคาได้ครั้งนี้ ข้าพเจ้ายินยอมชำระเงินส่วนที่ขาดทันที หรืออย่างช้าไม่เกิน 15 วัน นับแต่วันได้รับแจ้ง" & vbCrLf
   tmpstr = tmpstr + "ให้ไปชำระ" & vbCrLf
   tmpstr = tmpstr + "            6. ข้าพเจ้าจะนำสิ่งของที่ซื้อไว้ออกไปจากกรมทางหลวงทันที หรือไม่เกิน 7 วันทำการนับแต่" & vbCrLf
   tmpstr = tmpstr + "ข้าพเจ้าได้ชำระเงินค่าสิ่งของที่ซื้อครบถ้วนแล้ว ถ้าไม่มารับภายในกำหนด ข้าพเจ้ายินยอมให้กรมทางหลวงนำสิ่งของ" & vbCrLf
   tmpstr = tmpstr + "ที่ข้าพเจ้าซื้อทั้งหมดไปดำเนินการต่อไปตามที่เห็นสมควรได้ โดยข้าพเจ้าจะไม่เรียกร้องสิทธิแค่ค่าเสียหายใด ๆ จาก" & vbCrLf
   tmpstr = tmpstr + "กรมทางหลวง" & vbCrLf
   tmpstr = tmpstr + "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   Call mVSP.NewPage

   tmpstr = "|- " & mVSP.CurrentPage & " -|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())

   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "|            7. หลักประกันที่วางไว้ในการเข้าร่วมประมูลสู้ราคาเป็นจำนวนเงิน|" & sDataDisposal.ANN_ERN_AMT & "|บาท|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_7, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_7, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "|(ตัวหนังสือ|" & sDataDisposal.ANN_ERN_AMT_TH & "|)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_7_1, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_7_1, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "|ข้าพเจ้าจะขอรับคืนเมื่อได้ชำระค่าสิ่งของครบถ้วนแล้ว|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_7_2, "", tmpstr, mCol())
   
   tmpstr = "|            8. ในการโอนทะเบียนเครื่องจักร/ยานพาหนะ ค่าใช้จ่ายในการโอนและค่าใช้จ่ายอื่น ๆ ที่พึงมี" & vbCrLf
   tmpstr = tmpstr + "ข้าพเจ้าจะเป็นผู้เสียค่าใช้จ่ายเองทั้งหมด (กรณีที่ไม่มีการโอนกรรมสิทธิ์ตามกฏหมาย ข้อนี้ให้ตัดออก)" & vbCrLf & vbCrLf
   tmpstr = tmpstr + "            บันทึกข้อตกลงนี้ ทำขึ้นสองฉบับ มีข้อความถูกต้องตรงกัน ได้อ่านและเข้าใจแล้วทั้งสองฝ่าย" & vbCrLf
   tmpstr = tmpstr + "จึงเก็บไว้เป็นหลักฐานสำคัญฝ่ายละ 1 ฉบับ" & vbCrLf
   tmpstr = tmpstr + "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "|(ลงชื่อ)||ผู้ซื้อ|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_SIGN, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SIGN, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   tmpstr = "|(|" & sDataDisposal.BIDER_NAME & "|)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_SIGN, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SIGN, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
      tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "|(ลงชื่อ)||ประธานกรรมการดำเนินการขายทอดตลาด|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_SIGN, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SIGN, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   tmpstr = "|(|" & sDataDisposal.COMMITTEE_SALES1 & "|)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_SIGN, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SIGN, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
         tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "|(ลงชื่อ)||พยาน|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_SIGN, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SIGN, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
'   tmpstr = "|(|" & sDataDisposal.COMMITTEE_SALES2 & "|)|" & VSP_NEW_LINE
    tmpstr = "|(|" & "                                        " & "|)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_SIGN, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SIGN, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
    tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "|(ลงชื่อ)||พยาน|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_SIGN, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SIGN, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
'   tmpstr = "|(|" & sDataDisposal.COMMITTEE_SALES3 & "|)|" & VSP_NEW_LINE
    tmpstr = "|(|" & "                                        " & "|)|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_SIGN, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SIGN, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid

   mVSP.EndDoc
   ShowData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function



