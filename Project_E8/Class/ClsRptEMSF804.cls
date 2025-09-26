VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF804"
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
Private Const FRMT_INFORM = ">0|<3|<92" & VSP_NEW_LINE
Private Const FRMT_ANN_REMARK = ">0|>1|<6|>1|<87" & VSP_NEW_LINE
Private Const FRMT_GOV_INFORM = "^>0|13|<82" & VSP_NEW_LINE
Private Const FRMT_DETAIL = "^>0|<90|<5" & VSP_NEW_LINE
Private Const FRMT_PAGE2 = "^>0|^90|<5" & VSP_NEW_LINE
Private Const FRMT_INSIGN = ">0|^45|>8|^32|^10" & VSP_NEW_LINE
Private Const FRMT_AT = ">0|<3|<17|<75 " & VSP_NEW_LINE
Private Const FRMT_AMT = "^0|<60|^25|<5|<5 " & VSP_NEW_LINE
Private Const FRMT_SHOW_PLACE = "^0|<47|<45|<3 " & VSP_NEW_LINE
Private Const FRMT_SELL_OBJECT = "^0|<45|^40|<5|<5 " & VSP_NEW_LINE
Private Const FRMT_BID_DATE = "^0|<59|^4|^6|^10|<5|<6|<5 " & VSP_NEW_LINE
Private Const FRMT_AMT_TH = "^0|^1|^39|<50|<5 " & VSP_NEW_LINE
Private Const FRMT_BID_PLACE = "^0|^6|<84|<5 " & VSP_NEW_LINE
Private Const FRMT_BID_TIME = "^0|^10|^8|<72|<5 " & VSP_NEW_LINE
Private Const CONST_OPTION = "1"
Private Const CONST_ADJ_Y = 102
Private mAgrd As CgrdArray

Private Const c_MB_Footer = 150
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
Private lngAllpage As Long
Private lngmodpage As Long
Private Const Totalrow_per_Page = 10
Private sDataNoteHeader As clsPayOut
Private rptNoteHeader As clsRptEMSFNoteHeader


Public Property Set SetNoteHeader(value As clsPayOut)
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

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   Set sDataNoteHeader = New clsPayOut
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
   rptNoteHeader.C_FORM_NUMBER = "EMSS804"
   Set rptNoteHeader.SetVsp = mVSP
   rptNoteHeader.Initialize
   Set rptNoteHeader.SetPayOut = sDataNoteHeader
   rptNoteHeader.PrintHeadReportGarudaCenter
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
   Dim j As Long
   Dim n As Long
   Dim y1 As Long
   Dim y2 As Long
   Dim x1 As Long
   Dim x2 As Long
   Dim thLen As Long
   Dim sum As Double
   Dim lDetailCount As Long
   Dim txtHei As Double
   Dim FRMT_DATA As String
   Dim strArrTmp() As String
   Dim pData() As String
   Dim arrData() As String
   Dim strformat As String
   Dim strSellObjTmp1 As String
   Dim strSellObjTmp2 As String
   
   mVSP.Orientation = orPortrait
   mVSP.FontName = G_FONTNAMETOP
   mVSP.MarginLeft = 1560  '' 3 cm
   mVSP.MarginRight = 1040
   mVSP.MarginBottom = 600
   mVSP.MarginTop = 600
   mVSP.FontSize = 16
   mVSP.TableBorder = tbAll
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.AutoRTF = False

   If sDataNoteHeader Is Nothing Then GoTo BEFORE_EXIT
   mVSP.StartDoc (True)
   
   Call PrintHeadReport
   '''''''' ################################################
'   mVSP.TableBorder = tbAll
   '''''''' ################################################
   tmpstr = "|| " & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   mVSP.FontSize = 16
   'mVSP.TableBorder = tbAll
   tmpstr = "|ที่|" & Trim(sDataNoteHeader.DocNo) & " " & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_INFORM, "", tmpstr, mCol())
   x1 = mVSP.currentX
'15
   thLen = 0
   mVSP.penStyle = psDot
   y1 = mVSP.currentY - CONST_ADJ_Y
   thLen = CountThaiStringLength(Trim(sDataNoteHeader.DocNo))
   Call mVSP.DrawLine(x1, y1, x1 + (thLen * FONT_SIZE_16_SPACE), y1)
   mVSP.penStyle = psSolid
'   "^0|<572|<346|<52"
'   "^0|<540|<350|<50"
   strformat = "^0|<580|<300|<50" & VSP_NEW_LINE
   tmpstr = "|" & vbTab & vbTab & "ด้วยกรมทางหลวง มีความประสงค์จะขายทอดตลาด|" & Trim$(sDataNoteHeader.SellObject) & "|ซึ่งมี" & VSP_NEW_LINE
   Call CalText_MAdj(mVSP, strformat, tmpstr, 3, "0|0|0.98|0", pData, True)
   
   If UBound(pData) = 0 Then
      tmpstr = "|| " & VSP_NEW_LINE
      Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
      
      strformat = "^0|<580|<300|<50" & VSP_NEW_LINE
      tmpstr = "|" & vbTab & vbTab & "ด้วยกรมทางหลวง มีความประสงค์จะขายทอดตลาด|" & pData(0) & "|ซึ่งมี" & VSP_NEW_LINE
      Call mVSP.AddTable(strformat, "", tmpstr, mCol(), , , , , False)
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
      tmpstr = "|รายละเอียดตามบัญชีแนบท้ายประกาศนี้ และมีข้อกำหนดเงื่อนไข ดังนี้.-" & VSP_NEW_LINE
      Call mVSP.AddTable("^>0|<100" & VSP_NEW_LINE, "", tmpstr, mCol())
   ElseIf UBound(pData) > 0 Then
      strformat = "^0|<580|<350" & VSP_NEW_LINE
      tmpstr = "|" & vbTab & vbTab & "ด้วยกรมทางหลวง มีความประสงค์จะขายทอดตลาด|" & Trim$(sDataNoteHeader.SellObject) & VSP_NEW_LINE
      Call CalText_MAdj(mVSP, strformat, tmpstr, 3, "0|0|0.98", pData, True)
      
      If UBound(pData) = 0 Then
         tmpstr = "|| " & VSP_NEW_LINE
         Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
         
         strformat = "^0|<580|<350" & VSP_NEW_LINE
         tmpstr = "|" & vbTab & vbTab & "ด้วยกรมทางหลวง มีความประสงค์จะขายทอดตลาด|" & pData(0) & VSP_NEW_LINE
         Call mVSP.AddTable(strformat, "", tmpstr, mCol(), , , , , False)
         mVSP.penStyle = psDot
         y1 = mVSP.currentY
         mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
         Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 3, 3)
         mVSP.currentY = y1
         mVSP.penStyle = psSolid
         
         tmpstr = "|" & "ซึ่งมีรายละเอียดตามบัญชีแนบท้ายประกาศนี้ และมีข้อกำหนดเงื่อนไข ดังนี้.-" & VSP_NEW_LINE
         Call mVSP.AddTable("^>0|<100" & VSP_NEW_LINE, "", tmpstr, mCol(), , , , , False)
      ElseIf UBound(pData) > 0 Then
         strSellObjTmp1 = pData(0)
         strSellObjTmp2 = Mid$(Trim$(sDataNoteHeader.SellObject), Len(strSellObjTmp1) + 1)
      
         thLen = CountThaiStringLength(strSellObjTmp2)
         strformat = "|<1000" & VSP_NEW_LINE
         tmpstr = "|" & strSellObjTmp2 & " ซึ่งมีรายละเอียดตามบัญชีแนบท้ายประกาศนี้ และมีข้อกำหนดเงื่อนไข ดังนี้.-" & VSP_NEW_LINE
         Call CalText_MAdj(mVSP, strformat, tmpstr, 2, "0|0.98", arrData, True)
         
         If UBound(arrData) = 0 Then
            tmpstr = "|| " & VSP_NEW_LINE
            Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
            
            strformat = "^0|<580|<350" & VSP_NEW_LINE
            tmpstr = "|" & vbTab & vbTab & "ด้วยกรมทางหลวง มีความประสงค์จะขายทอดตลาด|" & strSellObjTmp1 & VSP_NEW_LINE
            Call mVSP.AddTable(strformat, "", tmpstr, mCol(), , , , , False)
            mVSP.penStyle = psDot
            y1 = mVSP.currentY
            mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
            Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 3, 3)
            mVSP.currentY = y1
            mVSP.penStyle = psSolid
            
            mVSP.currentX = mVSP.MarginLeft
            strformat = "^0|<1000" & VSP_NEW_LINE
            tmpstr = "|" & strSellObjTmp2 & " ซึ่งมีรายละเอียดตามบัญชีแนบท้ายประกาศนี้ และมีข้อกำหนดเงื่อนไข ดังนี้.-" & VSP_NEW_LINE
            Call mVSP.AddTable(strformat, "", tmpstr, mCol(), , , , , False)
            x1 = mVSP.currentX
            mVSP.penStyle = psDot
            y1 = mVSP.currentY - CONST_ADJ_Y
            Call mVSP.DrawLine(x1, y1, x1 + (thLen * FONT_SIZE_16_SPACE), y1)
            mVSP.penStyle = psSolid
         ElseIf UBound(arrData) > 0 Then
            strformat = "^0|<580|<350" & VSP_NEW_LINE
            tmpstr = "|" & vbTab & vbTab & "ด้วยกรมทางหลวง มีความประสงค์จะขายทอดตลาด|" & strSellObjTmp1 & VSP_NEW_LINE
            Call mVSP.AddTable(strformat, "", tmpstr, mCol(), , , , , False)
            mVSP.penStyle = psDot
            y1 = mVSP.currentY
            mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
            Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 3, 3)
            mVSP.currentY = y1
            mVSP.penStyle = psSolid
            
            strformat = "|<1000" & VSP_NEW_LINE
            tmpstr = "|" & strSellObjTmp2 & " ซึ่งมี" & VSP_NEW_LINE
            Call mVSP.AddTable(strformat, "", tmpstr, mCol(), , , , , False)
            x1 = mVSP.currentX
            mVSP.penStyle = psDot
            y1 = mVSP.currentY - CONST_ADJ_Y
            Call mVSP.DrawLine(x1, y1, x1 + (thLen * FONT_SIZE_16_SPACE), y1)
            mVSP.penStyle = psSolid
                        
            tmpstr = "|รายละเอียดตามบัญชีแนบท้ายประกาศนี้ และมีข้อกำหนดเงื่อนไข ดังนี้.-" & VSP_NEW_LINE
            Call mVSP.AddTable("^>0|<100" & VSP_NEW_LINE, "", tmpstr, mCol())
         End If
      End If
   Else
      tmpstr = "|| " & VSP_NEW_LINE
      Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

      strformat = "^0|<580|<300|<50" & VSP_NEW_LINE
      tmpstr = "|" & vbTab & vbTab & "ด้วยกรมทางหลวง มีความประสงค์จะขายทอดตลาด|" & Trim$(sDataNoteHeader.SellObject) & "|ซึ่งมี" & VSP_NEW_LINE
      
      Call mVSP.AddTable(strformat, "", tmpstr, mCol(), , , , , False)
      
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
      tmpstr = "|รายละเอียดตามบัญชีแนบท้ายประกาศนี้ และมีข้อกำหนดเงื่อนไข ดังนี้.-" & VSP_NEW_LINE
      Call mVSP.AddTable("^>0|<100" & VSP_NEW_LINE, "", tmpstr, mCol())
   End If
      
   tmpstr = "|" & vbTab & vbTab & "1.  สิ่งของทั้งหมดตามประกาศนี้ จะทำการขายทอดตลาดโดยวิธีประมูลด้วยปากเปล่า " & VSP_NEW_LINE
   Call mVSP.AddTable("^0|<100 " & VSP_NEW_LINE, "", tmpstr, mCol())
   tmpstr = "|" & vbTab & vbTab & "2.  ผู้ประสงค์จะเข้าประมูลสู้ราคาซื้อในการขายทอดตลาดต้องลงทะเบียนเพื่อเข้าร่วมการ " & VSP_NEW_LINE
'   Call mVSP.AddTable("^0|<100 " & VSP_NEW_LINE, "", tmpstr, mCol())
   Call mVSP.AddTable_MAdj("<0|<100" & VSP_NEW_LINE, tmpstr, mCol(), "0|1.20")
   
   Dim FRMT_DETAILs As String
   FRMT_DETAILs = "^0|<100" & VSP_NEW_LINE
   If sDataNoteHeader.AnnType = "D" Then
      tmpstr = "|ประมูลและต้องวางหลักประกันการเข้าประมูลสู้ราคาเป็นเงินสดหรือแคชเชียร์เช็ค (ตามบัญชีแนบท้ายประกาศ) แก่กรมทางหลวงพร้อมสำเนาทะเบียนบ้านและสำเนาบัตรประจำตัวประชาชน" & _
                     " กรณีเป็นนิติบุคคลต้องแนบหนังสือรับรองนิติบุคคลที่นายทะเบียนรับรองไม่เกิน 3 เดือนนับถึงวันที่ขายทอดตลาดและหนังสือมอบอำนาจ (ถ้ามี) เพื่อเป็นหลักประกันการเข้าสู้ราคา โดยกรมทางหลวงจะออกใบเสร็จให้ไว้เป็นหลักฐาน"
      Call mVSP.AddTable("<0|<100" & VSP_NEW_LINE, "", tmpstr, mCol())
'      Call mVSP.AddTable_MAdj("<0|<100" & VSP_NEW_LINE, tmpstr, mCol(), "1.00|0.98")
      
   Else
      tmpstr = "|ประมูลและต้องวางหลักประกันการเข้าประมูลสู้ราคาเป็นเงินสดหรือแคชเชียร์เช็คเป็นเงิน|" & sDataNoteHeader.Amt & "| " & VSP_NEW_LINE
      
      Call mVSP.AddTable("^0|<80|^20" & VSP_NEW_LINE, "", tmpstr, mCol())
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), "^0|<80|^20" & VSP_NEW_LINE, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
      tmpstr = "|บาท (|" & sDataNoteHeader.AmtTh & "|) แก่กรมทางหลวงพร้อมสำเนาทะเบียนบ้านและสำเนา|" & VSP_NEW_LINE
      Call mVSP.AddTable("^0|<7|^44|<50" & VSP_NEW_LINE, "", tmpstr, mCol(), , , , , False)
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), "^0|<7|^44|<50" & VSP_NEW_LINE, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
'      Dim countWhile As Long
'      countWhile = 0
'      While True
'         tmpstr = "|ประจำตัวประชาชน" & Space$(8 - countWhile) & "กรณีเป็นนิติบุคคลต้องแนบหนังสือรับรองนิติบุคคลที่นายทะเบียนรับรองไม่เกิน"
'         tmpstr = tmpstr & Space$(5 - countWhile) & "3" & Space$(IIf(countWhile + 1 >= 4, 1, 4 - countWhile)) & "เดือนนับ" & vbCrLf
'         tmpstr = tmpstr & "ถึงวันที่ขายทอดตลาดและหนังสือมอบอำนาจ" & Space$(IIf(countWhile + 1 >= 3, 1, 3 - countWhile)) & "(ถ้ามี)" & Space$(IIf(countWhile + 1 >= 3, 1, 3 - countWhile))
'         tmpstr = tmpstr & "เพื่อเป็นหลักประกันการเข้าสู้ราคา" & Space$(IIf(countWhile + 1 >= 4 <= 1, 1, 4 - countWhile)) & "โดยกรมทางหลวงจะออก" & vbCrLf
'         tmpstr = tmpstr & "ใบเสร็จรับเงินให้ไว้เป็นหลักฐาน" & VSP_NEW_LINE
'         countWhile = countWhile + 1
'         txtHei = 0
'         Call CalTable(mVSP, mCol(), FRMT_DETAILs, tmpstr, txtHei)
'         ' 1.)  1689.6
'         ' 2.)  1267.2
'         If txtHei <= 430 * 3 Then
'            GoTo EXIT_LOOP
'         End If
'      Wend
'
'EXIT_LOOP:
      tmpstr = "|บัตรประจำตัวประชาชน  กรณีเป็นนิติบุคคลต้องแนบหนังสือรับรองนิติบุคคลที่นายทะเบียนรับรองไม่เกิน 3 เดือนนับถึงวันที่ขายทอดตลาดและหนังสือมอบอำนาจ (ถ้ามี) เพื่อเป็นหลักประกันการเข้าสู้ราคา โดยกรมทางหลวงจะออกใบเสร็จให้ไว้เป็นหลักฐาน"

      Call mVSP.AddTable(FRMT_DETAILs, "", tmpstr, mCol())
   End If
      
   
   
   
   tmpstr = "|" & vbTab & vbTab & "สำหรับผู้ประมูลสู้ราคาซื้อในการขายทอดตลาดไม่ได้  กรมทางหลวงจะคืนหลักประกันการเข้า ร่วมประมูลสู้ราคา"
   tmpstr = tmpstr + "ซื้อภายในวันนั้น  โดยให้นำใบเสร็จรับเงินไปแสดงและลงนามรับหลักประกันคืน ในสมุดลง ทะเบียนผู้เข้าร่วมประมูลสู้ราคาซื้อ "
   tmpstr = tmpstr + "เว้นแต่ผู้ประมูลสู้ราคาได้  กรมทางหลวงจะคืนให้เมื่อชำระค่าสิ่งของครบ ถ้วนแล้ว  แต่หากผู้ประมูลสู้ราคาได้เพิกเฉยไม่มาลงนาม "
   tmpstr = tmpstr + "ในแบบบันทึกหลักฐานข้อตกลงซื้อสิ่งของจากการ ขายทอดตลาด  กรมทางหลวงมีสิทธิ์ริบหลักประกันได้ทันที" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAILs, "", tmpstr, mCol(), , , , , False)
   
   tmpstr = "|" & vbTab & vbTab & "3.  ผู้ประมูลสู้ราคาซื้อในการขายทอดตลาดได้  ต้องลงนามในแบบบันทึกหลักฐานข้อตกลงซื้อ "
   tmpstr = tmpstr + "สิ่งของจากการขายทอดตลาดโดยทันทีพร้อมชำระค่าสิ่งของทั้งหมดหรือวางมัดจำ ไว้เป็นเงินสดไม่ต่ำกว่าร้อยละ 30 ของราคาที่ประมูลสู้ราคาได้ "
   tmpstr = tmpstr + "และต้องชำระเงินที่ค้างชำระให้ครบภายใน 7 วันทำการ  นับตั้งแต่วันที่การขาย ทอดตลาดสำเร็จบริบูรณ์ "
   tmpstr = tmpstr + "จึงจะนำสิ่งของที่ประมูลได้ออกไปจากที่เก็บของกรมทางหลวง ถ้าเกินกำหนดดังกล่าว กรมทางหลวงจะถือว่าผู้ซื้อละเลยไม่ใช้ราคาและกรมทางหลวงมีสิทธิ์ "
   tmpstr = tmpstr + "ที่จะริบหลักประกันและเงินมัดจำที่วางไว้ ได้ทันทีและนำสิ่งของไปดำเนินการขายใหม่ หากได้เงินไม่คุ้มราคาและค่าขายทอดตลาดชั้นเดิม "
   tmpstr = tmpstr + "ผู้ซื้อซึ่งละเลยไม่ใช้ ราคา ต้องชำระเงินในส่วนที่ขาดนั้น" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAILs, "", tmpstr, mCol(), , , , , False)
   
   Call mVSP.NewPage
   tmpstr = "|- " & mVSP.CurrentPage & " -|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
   tmpstr = "|" & vbTab & vbTab & "4.  การชำระเงิน จะต้องชำระเป็นเงินสด หรือเช็คที่ธนาคารเซ็นสั่งจ่ายลงวันที่ที่ใช้เช็คชำระ "
   tmpstr = tmpstr + "ต่อเจ้าหน้าที่หรือก่อนวันนั้นไม่เกิน 3 วันทำการก็ได้ เจ้าหน้าที่ของกรมทางหลวงจะออกใบเสร็จรับเงินให้ไว้เป็นหลักฐาน" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAILs, "", tmpstr, mCol())

   tmpstr = "|" & vbTab & vbTab & "5.  เมื่อชำระเงินเรียบร้อยแล้วผู้ประมูลซื้อได้ต้องขนสิ่งของที่ซื้อนั้นออกจากบริเวณที่เก็บ "
   tmpstr = tmpstr + "ของกรมทางหลวงภายใน 7 วันทำการ  ถ้าไม่ขนออกไปตามระยะเวลาที่กำหนดนี้  กรมทางหลวงสงวนสิทธิ์ที่จะริบสิ่งของดังกล่าว "
   tmpstr = tmpstr + "ไปดำเนินการขายใหม่  โดยไม่มีการผ่อนปรนให้ก็ได้" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAILs, "", tmpstr, mCol())
   
   tmpstr = "|" & vbTab & vbTab & "6.  กรมทางหลวงทรงไว้ซึ่งสิทธิ์ที่จะขายหรือยกเลิกการขายทอดตลาดนี้เสียก็ได้ ถ้าเห็นว่าราคาสูงสุด "
   tmpstr = tmpstr + "ที่ผู้ประมูลสู้ราคาเสนอให้นั้นยังไม่เป็นที่พอใจ  ในกรณีเช่นนี้ผู้เข้าประมูลสู้ราคา จะเรียกร้องค่าเสียหายหรือค่าใช้จ่ายใดๆ ไม่ได้ทั้งสิ้น"
   tmpstr = tmpstr + "" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAILs, "", tmpstr, mCol())
   
   tmpstr = "|" & vbTab & vbTab & "7.  กรมทางหลวง  จะทำการโอนทะเบียนเครื่องจักร/ยานพาหนะให้ผู้ประมูลสู้ราคาซื้อ  เมื่อได้ "
   tmpstr = tmpstr + "ชำระเงินครบถ้วนแล้ว  ค่าใช้จ่ายในการโอนทะเบียน  ผู้รับโอนต้องเสียค่าโอนรวมตลอดทั้งค่าใช้จ่ายอื่นๆ ที่พึงมี ทั้งหมด "
   tmpstr = tmpstr + "กรมทางหลวงจะเป็นผู้แจ้งและมอบหลักฐานให้กับนายทะเบียนโดยตรง  จะไม่ยินยอมให้ผู้ประมูลสู้ราคา ซื้อถือไปเอง "
   tmpstr = tmpstr + " แต่จะมอบสำเนาหนังสือแจ้งนายทะเบียนเท่านั้น ให้ผู้ประมูลสู้ราคาซื้อ เพื่อนำไปติดต่อทำการโอน กับนายทะเบียนต่อไป"
   tmpstr = tmpstr + "" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAILs, "", tmpstr, mCol(), , , , , False)

   
   tmpstr = "|" & vbTab & vbTab & "8.  การขายเครื่องจักร/ยานพาหนะที่ยุบรวมเป็นเศษเหล็ก ไม่มีการโอนทะเบียนให้" & VSP_NEW_LINE
   Call mVSP.AddTable("^>0|<100" & VSP_NEW_LINE, "", tmpstr, mCol())
   
   If sDataNoteHeader.OrgName <> "" Then
      tmpstr = "|" & vbTab & vbTab & "9.  ผู้สนใจ ให้ติดต่อขอดูสภาพสิ่งของที่จะขายได้ ณ ที่" & sDataNoteHeader.OrgName & " ในวันและเวลาราชการ  " & sDataNoteHeader.InGovTimeBy
      
      Call CalText(mVSP, "^0|<100" & VSP_NEW_LINE, tmpstr & VSP_NEW_LINE, 2, strArrTmp)
      If UBound(strArrTmp) >= 1 Then
         Call mVSP.AddTable("^>0|<100" & VSP_NEW_LINE, "", strArrTmp(0) & VSP_NEW_LINE, mCol(), , , , , False)
         For j = 1 To UBound(strArrTmp)
            Call mVSP.AddTable("^>0|<100" & VSP_NEW_LINE, "", "|" & strArrTmp(j) & IIf(j <> UBound(strArrTmp), VSP_NEW_LINE, ""), mCol(), , , , , False)
         Next j
      Else
         Call mVSP.AddTable("^>0|<100" & VSP_NEW_LINE, "", tmpstr & VSP_NEW_LINE, mCol(), , , , , False)
      End If
   Else
      tmpstr = "|" & vbTab & vbTab & "9.  ผู้สนใจ ให้ติดต่อขอดูสภาพสิ่งของที่จะขายได้ ณ ที่|" & sDataNoteHeader.OrgName & VSP_NEW_LINE
      
      Call mVSP.AddTable("^>0|<65|<35" & VSP_NEW_LINE, "", tmpstr, mCol(), , , , , False)
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), "^0|<65|<35" & VSP_NEW_LINE, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
      tmpstr = "|ในวันและเวลาราชการ  " & sDataNoteHeader.InGovTimeBy & "|" & VSP_NEW_LINE
      Call mVSP.AddTable(FRMT_DETAIL, "", tmpstr, mCol())
   End If
   
   tmpstr = "|" & vbTab & vbTab & "10.  กำหนดการขายทอดตลาดโดยวิธีประมูลสู้ราคาด้วยปากเปล่าในวันที่|" & sDataNoteHeader.BidDay & "|เดือน" & VSP_NEW_LINE
'  tmpstr = "|" & vbTab & vbTab & "10. กำหนดการขายทอดตลาดโดยวิธีประมูลสู้ราคาด้วยปากเปล่าในวันที่|" & sDataNoteHeader.BidDay & "|เดือน|" & "พฤศจิกายน" & "|พ.ศ.|" & sDataNoteHeader.BidYear & ";"
   
   Call mVSP.AddTable("^>0|<80|^8|<10" & VSP_NEW_LINE, "", tmpstr, mCol(), , , , , False)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), "^0|<80|^8|<10" & VSP_NEW_LINE, 3, 3)
'   Call DrawLineHorizonSpecial(mVSP, mCol(), "^0|<72|^7" & VSP_NEW_LINE, 5, 5)
   'Call DrawLineHorizonSpecial(mVSP, mCol(), "^5|<58|^4|^6|^14|<5|<6;", 7, 7)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   Dim tmpFormat As String
   Dim tmpCurrentY As Double
   
   tmpstr = "|" & sDataNoteHeader.BidMonth & "|พ.ศ.|" & sDataNoteHeader.BidYear & "|"
   'tmpstr = "|พ.ศ.|" & "9999|"
   
   tmpCurrentY = mVSP.currentY
   Call mVSP.AddTable("^0|^12|<6|^8|<70" & VSP_NEW_LINE, "", tmpstr, mCol(), , , , , False)
   
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   mVSP.penStyle = psDot
   Call DrawLineHorizonSpecial(mVSP, mCol(), "^0|^12|<6|^8|<70" & VSP_NEW_LINE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), "^0|^12|<6|^8|<70" & VSP_NEW_LINE, 4, 4)
   mVSP.currentY = tmpCurrentY
   mVSP.penStyle = psSolid
   
   mVSP.currentY = tmpCurrentY
   
   tmpstr = "|" & vbTab & vbTab & vbTab & "       ณ ที่ " & sDataNoteHeader.BidPlace & " ตั้งแต่ เวลา " & sDataNoteHeader.BidTime & " น. เป็นต้นไป |" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DETAILs, "", tmpstr, mCol())
    
    tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   tmpstr = "|ประกาศ ณ วันที่ " & sDataNoteHeader.DocDay & " เดือน " & sDataNoteHeader.DocMonth & " พ.ศ. " & sDataNoteHeader.DocYear & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())

   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())

   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
'
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
'
'
   tmpstr = "|" & Trim(sDataNoteHeader.SIGN_NAME) & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())

   tmpstr = "|" & Trim(sDataNoteHeader.SIGN_POS) & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())
   
   tmpstr = "|ปฏิบัติราชการแทนอธิบดีกรมทางหลวง|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_PAGE2, "", tmpstr, mCol())

   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
'
   tmpstr = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_GOV_INFORM, "", tmpstr, mCol())
   
'
   If sDataNoteHeader.ANN_REMARK <> "" Then
      tmpstr = "|หมายเหตุ " & sDataNoteHeader.ANN_REMARK & "|" & VSP_NEW_LINE
      y1 = mVSP.currentY + 370
      Call mVSP.AddTable_MAdj(FRMT_DETAIL, tmpstr, mCol(), "0|0.95|")
'      mVSP.penStyle = psDot
      y2 = mVSP.currentY
      mVSP.currentY = y1 - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ANN_REMARK, 3, 3)
      mVSP.currentY = y2
      mVSP.penStyle = psSolid
   End If
   
   mVSP.EndDoc
   ShowData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function


