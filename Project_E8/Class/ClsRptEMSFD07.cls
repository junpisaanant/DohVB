VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSFD07"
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
Private Const MODULE_NAME As String = "clsRptEMSFD07"
Private Const FRMT_REPORT1 = "<5|<18|^6|^43|^8|<20" & VSP_NEW_LINE
Private Const FRMT_REPORT2 = "^29|^8|^20|^5|^5|^5|^8|<20" & VSP_NEW_LINE
Private Const FRMT_REPORT3 = "^5|^9|^13|^2|<8|<20|^5|^5|^5|^8|<10|<10" & VSP_NEW_LINE
Private Const FRMT_REPORT4 = "<3|^19|^5|^2|<8|<20|^5|^5|^5|^8|^10|^10" & VSP_NEW_LINE
Private Const FRMT_REPORT5 = "<3|~<19|^5|^2|<8|<20|^5|^5|^5|^1|^6|^1|^6|^8|^6" & VSP_NEW_LINE
Private Const FRMT_REPORT6 = "^5|^90|^5" & VSP_NEW_LINE

Private Const FRMT_TABLE_AMOUNT = "^6|^6|^8|^7|^12|^50|^11" & VSP_NEW_LINE
Private Const FRMT_TABLE_NO_AMOUNT = "^6|^6|^8|^7|^12|^50|^11" & VSP_NEW_LINE
Private Const FRMT_DATA_AMOUNT = "^6|^6|^8|^7|<12|<50|>11" & VSP_NEW_LINE
Private Const FRMT_DATA_AMOUNT_MACHINE = "^6|^6|^8|^7|^12|<50|>11" & VSP_NEW_LINE
Private Const FRMT_DATA_NO_AMOUNT = "^6|^6|^8|^7|<12|<50|>11" & VSP_NEW_LINE
Private Const FRMT_DATA_NO_AMOUNT_MACHINE = "^6|^6|^8|^7|^12|<50|>11" & VSP_NEW_LINE
'Private Const FRMT_DATA_NO_AMOUNT = "^6|>8|<7|^7|<12|<60" & VSP_NEW_LINE

Private Const FRMT_ENDPAGE = ">5|^20|<7|>7|^22|<8|>6|^20|<5" & VSP_NEW_LINE
'Private Const FRMT_ENDPAGE = "<33|<34|<33" & VSP_NEW_LINE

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
Private lngAllpage As Long
Private lngmodpage As Long
Private Const Totalrow_per_Page = 10
Private sData As clsF126
Private yPos As Double

Public Property Set SetF126(value As clsF126)
   Set sData = value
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
Dim tmpstr As String
Dim formatCell As String
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim mb As Long
Dim x1 As Long
Dim y1 As Long
Dim x2 As Long
Dim y2 As Long
Dim mleft As Double
Dim mRight As Double
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mb = mVSP.MarginBottom
      
   mVSP.FontBold = False
   mVSP.FontSize = 12
   mVSP.MarginBottom = c_MB_Footer
   mVSP.TableBorder = tbNone
   
   mleft = mVSP.MarginLeft
   mRight = mVSP.MarginRight
   mVSP.MarginRight = 0
   mVSP.MarginLeft = 0
   
   tmpstr = "||||||||" & VSP_NEW_LINE
   If sData.getIsShowMoney Then
      Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
      Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   Else
      Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   End If
  
   If sData.getApprRole = "" Then sData.setApprRole = "ผู้อนุมัติ"

   
   
   tmpstr = "||||ได้ตรวจรับสิ่งของตามรายการข้างบนนี้ถูกต้อง||ลงชื่อ||" & sData.getApprRole & "" & VSP_NEW_LINE
      
   x1 = mVSP.currentX
   
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 8, 8)
   
   mVSP.currentY = y1
   mVSP.penStyle = psSolid

   If sData.getAuditRole = "" Then sData.setAuditRole = "ผู้ตรวจทาน"

   tmpstr = "ลงชื่อ||" & sData.getAuditRole & "||ยกเว้นตามรายการที่||(|" & sData.getApprName & "|)" & VSP_NEW_LINE
   formatCell = ">5|^20|<7|>5|>10|<19|>9|^20|<5" & VSP_NEW_LINE
   Call mVSP.AddTable(formatCell, "", tmpstr, mCol())

   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), formatCell, 6, 6)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 8, 8)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   If sData.getAccRole = "" Then sData.setAccRole = "ผู้ลงบัญชีจ่าย"
   If sData.getStoreRole = "" Then sData.setStoreRole = "เจ้าหน้าที่พัสดุ"
   
   tmpstr = "ลงชื่อ||" & sData.getAccRole & "|ลงชื่อ||" & sData.getStoreRole & "||รับรองว่ารายการตามที่แจ้งข้างบนนี้ถูกต้องแล้ว|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())

   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 5, 5)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "(|" & sData.getAccName & "|)|(|" & sData.getStoreName & "|)|เมื่อวันที่|" & ThaiDate(sData.getApprDate) & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 8, 8)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   
   tmpstr = "วันที่|" & ThaiDate(sData.getAccDate) & "||วันที่|" & ThaiDate(sData.getStoreDate) & "||ลงชื่อ||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 8, 8)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   If sData.getSenderRole = "" Then sData.setSenderRole = "ผู้ส่งมอบ"
   If sData.getHeadStoreRole = "" Then sData.setHeadStoreRole = "หัวหน้าพัสดุ"
   
   tmpstr = "ลงชื่อ|| " & sData.getSenderRole & " |ลงชื่อ||" & sData.getHeadStoreRole & "|(|" & sData.getHeadOffName & "|)" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 8, 8)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   tmpstr = "(|" & sData.getSenderName & "|)|(|" & sData.getHeadStoreName & "|)|ตำแหน่ง|" & sData.getHeadOffPos & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 8, 8)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
         
   If sData.getHeadOffRole = "" Then sData.setHeadOffRole = "หัวหน้าหน่วยงาน"
         
   tmpstr = "วันที่|" & ThaiDate(sData.getSenderDate) & "||วันที่|" & ThaiDate(sData.getHeadStoredate) & "|||(" & sData.getHeadOffRole & ")|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_ENDPAGE, 5, 5)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   
   mVSP.MarginBottom = mb
   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb
   
   mVSP.MarginLeft = mleft
   mVSP.MarginRight = mRight
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Call PrintHeadReport
   Call PrintHeaderTable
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
Dim tmpstr As String
Dim CurY1 As Long
Dim curY2 As Long
Dim CurY3 As Long
Dim CurY4 As Long
Dim CurY5 As Long
Dim CurY6 As Long
Dim CurY7 As Long
Dim CurY8 As Long

   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   mVSP.TableBorder = tbNone
   mVSP.FontBold = False
   mVSP.FontSize = 12
   
   tmpstr = "|||||พ. 1-26" & VSP_NEW_LINE
   Call mVSP.StartTable
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol())
   Call mVSP.TableCell(mVSP.FontSize, tcFontSize, 1, 6)
   Call mVSP.EndTable

   CurY1 = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(1) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดบนเลขที่
   tmpstr = "เลขที่|" & sData.getDocNo & "||ใบส่งพัสดุและโอนย้ายเครื่องจักรกล - ยานพาหนะ||กรมทางหลวง" & VSP_NEW_LINE
   Call mVSP.StartTable
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol())
   Call mVSP.TableCell(True, tcFontBold, 1, 4)
   Call mVSP.TableCell(mVSP.FontSize + 3, tcFontSize, 1, 4)
   Call mVSP.TableCell(mVSP.FontSize, tcFontSize, 1, 6)
   Call mVSP.EndTable

   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(1) + mVSP.MarginLeft, mVSP.currentY)    'เส้นปิดล่างเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY1, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้ายเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY1, mVSP.MarginLeft + mCol(0), mVSP.currentY) 'ปิดกลางเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), CurY1, mVSP.MarginLeft + mCol(1), mVSP.currentY)  'ปิดขวาเลขที่

   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(2), mVSP.currentY, mVSP.MarginLeft + mCol(3), mVSP.currentY) 'เส้นปิดบนอ้างถึง|เลขที่
   curY2 = mVSP.currentY

   tmpstr = "ประเภทการโอนย้าย|อ้างถึง|เลขที่|วันที่|เดือน|พ.ศ.||เริ่มใช้ 19 ธ.ค. 2545" & VSP_NEW_LINE
   Call mVSP.StartTable
   Call mVSP.AddTable(FRMT_REPORT2, "", tmpstr, mCol())
   Call mVSP.TableCell(mVSP.FontSize, tcFontSize, 1, 8)
   Call mVSP.EndTable
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), mVSP.currentY, mCol(5) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
      
   CurY3 = mVSP.currentY
   'tmpstr = "พัสดุ|เครื่องจักร|หมายเลขเครื่องจักร||ใบเบิก|||" & VSP_NEW_LINE
   '" & sData.get & "
    tmpstr = "พัสดุ|เครื่องจักรกล|หมายเลขเครื่องจักรกล||ใบเบิก|" & sData.getF104No & "|" & ChangeFullDate(sData.getF104Date) & "|||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT3, "", tmpstr, mCol())
      
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY3, mCol(2) + mVSP.MarginLeft, CurY3) 'เส้นปิดบนพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
      
   CurY4 = mVSP.currentY
   
   If sData.getDocType = CONST_DOCTYPE_MACHINE Then
      tmpstr = "|/|"
   ElseIf sData.getDocType = CONST_DOCTYPE_ITEM Then
      tmpstr = "/||"
   End If
   yPos = mVSP.currentY
   tmpstr = tmpstr & sData.getDohNo & "||ใบสั่งซื้อ/จ้าง|" & sData.getF128No & "|" _
            & ChangeFullDate(sData.getF128Date) & "||   แผ่นที่ " & mVSP.CurrentPage _
            & "|ของ     แผ่น" & VSP_NEW_LINE
            
   Call mVSP.AddTable(FRMT_REPORT3, "", tmpstr, mCol())
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY - 20, mCol(2) + mVSP.MarginLeft, mVSP.currentY - 20) 'เส้นปิดล่างสุดพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY3, mVSP.MarginLeft, mVSP.currentY - 20) 'เส้นปิดซ้ายพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY3, mVSP.MarginLeft + mCol(0), mVSP.currentY - 20) 'เส้นปิด2พัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), CurY3, mVSP.MarginLeft + mCol(1), mVSP.currentY - 20) 'เส้นปิด3พัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(2), CurY3, mVSP.MarginLeft + mCol(2), mVSP.currentY - 20) 'เส้นปิด4พัสดุ|เครื่องจักร
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY4, mVSP.MarginLeft + mCol(11), CurY4) 'เส้นปิดบนแผ่นที่|ของ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY - 20, mVSP.MarginLeft + mCol(11), mVSP.currentY - 20) 'เส้นปิดล่างแผ่นที่|ของ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY4, mVSP.MarginLeft + mCol(9), mVSP.currentY - 20) 'เส้นปิดซ้ายแผ่นที่|ของ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY4, mVSP.MarginLeft + mCol(11), mVSP.currentY - 20) 'เส้นปิดขวาแผ่นที่|ของ
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
   
   
   CurY5 = mVSP.currentY
   tmpstr = "|ศูนย์เครื่องจักรกล|รหัส||เอกสารอื่น|" & sData.getOtherDocNo & "|" & ChangeFullDate(sData.getOtherDocDate) & "||สำเนาฉบับที่|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT4, "", tmpstr, mCol())
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY5 + 20, mVSP.MarginLeft + mCol(11), CurY5 + 20) 'เส้นปิดบนสำเนาฉบับที่|
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY - 20, mVSP.MarginLeft + mCol(11), mVSP.currentY - 20) 'เส้นล่างบนสำเนาฉบับที่|
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY5 + 20, mVSP.MarginLeft + mCol(9), mVSP.currentY - 20) 'เส้นปิดซ้ายสำเนาฉบับที่|
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(10), CurY5 + 20, mVSP.MarginLeft + mCol(10), mVSP.currentY - 20) 'เส้นปิดกลางสำเนาฉบับที่|
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY5 + 20, mVSP.MarginLeft + mCol(11), mVSP.currentY - 20) 'เส้นปิดขวาสำเนาฉบับที่|
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY5 + 20, mCol(2) + mVSP.MarginLeft, CurY5 + 20) 'เส้นปิดบนหน่วยงาน|รหัส
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างหน่วยงาน|รหัส
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
      
   CurY6 = mVSP.currentY
   tmpstr = "จาก|" & sData.getOldOrgName & "|" & sData.getOldOrgCode & "||ใบส่งของผู้ขาย|" & sData.getSendDocNo & "|" & ChangeFullDate(sData.getSendDocDate) & "||งวด||วันที่|เดือน|พ.ศ." & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT5, "", tmpstr, mCol(), , , , , False)
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY6 + 20, mVSP.MarginLeft + mCol(14), CurY6 + 20) 'ปิดบนวันที่|เดือน
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), mVSP.currentY, mVSP.MarginLeft + mCol(14), mVSP.currentY) 'ปิดกลางวันที่|เดือน
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY6 + 20, mVSP.MarginLeft + mCol(10), CurY6 + 20) 'ปิดบนงวด
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY, mVSP.MarginLeft + mCol(10), mVSP.currentY)   'ปิดกลางงวด
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างจาก|แขวงการทาง
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
   
   CurY7 = mVSP.currentY
   tmpstr = "ถึง|" & sData.getNewOrgName & "|" & sData.getNewOrgCode & "||ชื่อผู้ขาย|" & sData.getSupplierName & "|||||" & sData.getPaymentPeriod & "||" & ChangeFullDate(sData.getDocDate) & "" & VSP_NEW_LINE
                                                  
   Call mVSP.AddTable(FRMT_REPORT5, "", tmpstr, mCol(), , , , , False)
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), mVSP.currentY, mVSP.MarginLeft + mCol(14), mVSP.currentY) 'ปิดล่างวันที่|เดือน
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY6 + 20, mVSP.MarginLeft + mCol(11), mVSP.currentY) 'ปิดซ้าย1วันที่|เดือน
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(12), CurY6 + 20, mVSP.MarginLeft + mCol(12), mVSP.currentY) 'ปิดซ้าย2วันที่|เดือน
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(13), CurY6 + 20, mVSP.MarginLeft + mCol(13), mVSP.currentY) 'ปิดซ้าย3วันที่|เดือน
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(14), CurY6 + 20, mVSP.MarginLeft + mCol(14), mVSP.currentY) 'ปิดซ้าย4วันที่|เดือน
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างถึง|ส่วนยานพาหนะ
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY6, mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดซ้ายถึง|ส่วนยานพาหนะ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY5 + 20, mVSP.MarginLeft + mCol(0), mVSP.currentY) 'เส้นปิด2ถึง|ส่วนยานพาหนะ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), CurY5 + 20, mVSP.MarginLeft + mCol(1), mVSP.currentY) 'เส้นปิด3ถึง|ส่วนยานพาหนะ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(2), CurY5 + 20, mVSP.MarginLeft + mCol(2), mVSP.currentY) 'เส้นปิด4ถึง|ส่วนยานพาหนะ
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY, mVSP.MarginLeft + mCol(10), mVSP.currentY)   'ปิดล่างงวด
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY6 + 20, mVSP.MarginLeft + mCol(9), mVSP.currentY) 'ปิดซ้ายงวด
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(10), CurY6 + 20, mVSP.MarginLeft + mCol(10), mVSP.currentY) 'ปิดขวางวด
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mVSP.MarginLeft + mCol(8), mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), curY2, mVSP.MarginLeft + mCol(3), mVSP.currentY) 'เส้นปิดซ้าย1อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(4), curY2, mVSP.MarginLeft + mCol(4), mVSP.currentY) 'เส้นปิดซ้าย2อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(5), curY2, mVSP.MarginLeft + mCol(5), mVSP.currentY) 'เส้นปิดซ้าย3อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(6), curY2, mVSP.MarginLeft + mCol(6), mVSP.currentY) 'เส้นปิดซ้าย4อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(7), curY2, mVSP.MarginLeft + mCol(7), mVSP.currentY) 'เส้นปิดซ้าย5อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(8), curY2, mVSP.MarginLeft + mCol(8), mVSP.currentY) 'เส้นปิดซ้าย6อ้างถึง|เลขที่
   
   mVSP.FreeLine
   mVSP.FontSize = fz + 2
   Call mVSP.AddTable(FRMT_REPORT6, "", "|สิ่งของตามรายการที่ปรากฏได้จัดส่งและโอนย้ายมาอยู่ในความรับผิดชอบของท่านดังรายละเอียดต่อไปนี้|" & VSP_NEW_LINE, mCol())
   
   'mVSP.FreeLine
   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadReport", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tmpstr As String
Dim FRMT_TABLE1 As String

   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = 12
   mVSP.FontBold = False


   FRMT_TABLE1 = FRMT_TABLE_AMOUNT
   
 '  mVSP.currentY = mVSP.currentY - (CONST_ADJ_Y * 4)
   curY = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)  'เส้นปิดบน
   tmpstr = "ลำดับ|จำนวน|หน่วย|รหัส|หมายเลขพัสดุ|รายการ|ราคา" & VSP_NEW_LINE

   
   
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())

   tmpstr = "ที่||นับ|ยี่ห้อ|||(บาท)" & VSP_NEW_LINE


   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())

   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   curY = mVSP.currentY
   
   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub
Private Function getDetail(Index As Long) As String
On Error GoTo ErrHandle
   Dim str As String
   str = ""
   With sData.getDetail(Index)
      
      If .GroupName <> "" Then
         If str <> "" Then str = str & " "
         str = str & .GroupName
      End If
      
      If .MakeName <> "" Then
         If str <> "" Then str = str & " "
         str = str & "ยี่ห้อ " & .MakeName
      End If
      
      If .LicenseNum <> "" Then
         If str <> "" Then str = str & " "
         str = str & "หมายเลขทะเบียนรถ " & .LicenseNum
      End If
      
      If .EngineNum <> "" Then
         If str <> "" Then str = str & " "
         str = str & "หมายเลขเครื่องยนต์ " & .EngineNum
      End If
      
      If .ChassisNum <> "" Then
         If str <> "" Then str = str & " "
         str = str & "หมายเลขตัวรถ " & .ChassisNum
      End If
      
      If .Remark <> "" Then
         If str <> "" Then str = str & vbNewLine
         str = str & "หมายเหตุ: " & .Remark
      End If
   End With
   getDetail = str
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetTetail")
   Err.Raise gErrhandler.LastErrNo, "GetTetail", gErrhandler.LastErrMsg
End Function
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
Dim texHi As Double
Dim MAX_TEXT_HI_PER_PAGE As Double
Dim enptRow As Boolean
   MAX_TEXT_HI_PER_PAGE = 3144
   mVSP.Orientation = orLandscape
   mVSP.FontName = G_FONTNAMETOP
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = c_MB_Data
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbAll
   mVSP.AutoRTF = False

   If sData Is Nothing Then GoTo BEFORE_EXIT

   recordCount = sData.getDetailCount


   If sData.getIsShowMoney Then
      If sData.IsMachine Then
         FRMT_DATA = FRMT_DATA_AMOUNT_MACHINE
      Else
         FRMT_DATA = FRMT_DATA_AMOUNT
      End If
   Else
      If sData.IsMachine Then
         FRMT_DATA = FRMT_DATA_NO_AMOUNT_MACHINE
      Else
         FRMT_DATA = FRMT_DATA_NO_AMOUNT
      End If
   End If
   
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   
   mVSP.StartDoc (True)
   lDetailCount = 1
   sum = 0
   texHi = 0
   
   For i = 1 To recordCount
      If texHi >= MAX_TEXT_HI_PER_PAGE Then
         texHi = 0
         mVSP.NewPage
      End If
      With sData.getDetail(i)
         tmpstr = i & "|" & .getItemCount _
                    & "|" & .getUnit & "|" & .getMakeCode _
                    & "|" & .getDOHCode & "|"
         If m_FORM_NUMBER = "EMSSD07" Then
            tmpstr = tmpstr & .getDetail & "|"
         Else
            'tmpstr = tmpstr & getDetail(i) & "|"
            tmpstr = tmpstr & .getDetail & "|"
         End If
         If sData.getIsShowMoney Then
            tmpstr = tmpstr & Format_Number(.getAmount)
            sum = sum + val(Format_Number(.getAmount, 2, False))
         End If
         
         tmpstr = tmpstr & "" & VSP_NEW_LINE
      End With
      Call CalTable(mVSP, mCol, FRMT_DATA, tmpstr, texHi)
      Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol(), , , , , , , True)
  
      lDetailCount = lDetailCount + 1
   Next i
   
   Do
      Call CalTable(mVSP, mCol, FRMT_DATA, "||||||" & VSP_NEW_LINE, texHi)
      If texHi >= MAX_TEXT_HI_PER_PAGE Then Exit Do
      Call mVSP.AddTable(FRMT_DATA, "", "||||||" & VSP_NEW_LINE, mCol())
   Loop
   
   Call printSummary(sum, lDetailCount - 1, FRMT_DATA)

   mVSP.EndDoc
   ShowData = True
   
      
   With mVSP
      For i = 1 To .PageCount
         .StartOverlay CInt(i)
         .currentY = yPos
         .currentX = .PageWidth - 1700
         .FontName = G_FONTNAMEPAGEDATE
         .FontSize = G_FONTSIZEPAGEDATE
         .FontBold = G_FONTBOLDPAGEDATE
         .Text = .PageCount
         .EndOverlay
      Next i
   End With
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
Private Sub printSummary(summary As Double, detailCount As Long, FRMT_DATA As String)
On Error GoTo ErrHandle

   Dim tmpstr As String
   
   
   tmpstr = "|||||รวม " & detailCount & " รายการ "
   
   If sData.getIsShowMoney Then
      tmpstr = tmpstr & "(" & modUtil.ConvertBathtoString(summary) & ")|" & Format_Number(summary & "") & "" & VSP_NEW_LINE
   Else
      tmpstr = tmpstr & "|" & VSP_NEW_LINE
   End If
   
   
   Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printSummary")
   Err.Raise gErrhandler.LastErrNo, "printSummary", gErrhandler.LastErrMsg
End Sub
Private Function ChangeDate(pDate As String) As String
   If val(left$(pDate, 4)) <> 0 Then
      ChangeDate = "|" & val(Mid$(pDate, 9, 2)) & "|" & ShortMonthTH(val(Mid$(pDate, 6, 2))) & "|" & val(left$(pDate, 4)) + 543 & "|"
   Else
      ChangeDate = "||||"
   End If
End Function

Private Function ChangeFullDate(pDate As String) As String
   If Len(pDate) = 0 Then ChangeFullDate = "||": GoTo BEFORE_EXIT
   If val(left$(pDate, 4)) + 543 > 0 Then
      ChangeFullDate = val(Mid$(pDate, 9, 2)) & "|" & ShortMonthTH(val(Mid$(pDate, 6, 2))) & "|" & val(left$(pDate, 4)) + 543
   Else
      ChangeFullDate = "||"
   End If
BEFORE_EXIT:
End Function

Private Sub Cal_all_page()
On Error GoTo ErrHandle
   
   If (mAgrd.ItemCount Mod Totalrow_per_Page) = 0 Then
      lngAllpage = mAgrd.ItemCount / Totalrow_per_Page
   Else
      lngAllpage = mAgrd.ItemCount / Totalrow_per_Page
      If right(Format(lngAllpage, "##0.##"), 3) < 0.5 Then
         lngAllpage = CLng(lngAllpage + 1)
      End If
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_all_page")
   Err.Raise gErrhandler.LastErrNo, "Cal_all_page", gErrhandler.LastErrMsg
End Sub


