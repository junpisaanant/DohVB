VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF203"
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
Private Const MODULE_NAME As String = "clsRptEMSF203"
Private Const FRMT_REPORT1 = "<5|<18|^6|^43|^8|<20;"
Private Const FRMT_REPORT2 = "^29|^8|^20|^5|^5|^5|^8|<20;"
Private Const FRMT_REPORT3 = "^5|^9|^13|^2|<8|<20|^5|^5|^5|^8|<10|<10;"
Private Const FRMT_REPORT4 = "<5|^16|^6|^2|<8|<20|^5|^5|^5|^8|^10|^10;"
Private Const FRMT_REPORT5 = "<5|~<16|^6|^2|<8|<20|^5|^5|^5|^1|^6|^1|^6|^8|^6;"
Private Const FRMT_REPORT6 = "^100|;"

Private Const FRMT_TABLE1 = "^6|^8|^7|^7|^12|^50|^10;"
Private Const FRMT_DATA = "^6|>8|<7|^7|<12|<50|>10;"

Private Const FRMT_ENDPAGE = "<33|<34|<33;"

Private Const CONST_OPTION = "1"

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
   Call mAgrd.Init(C_COLUMN)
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
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim mb As Long
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mb = mVSP.MarginBottom
      
   mVSP.FontBold = False
   mVSP.FontSize = 12
   mVSP.MarginBottom = c_MB_Footer
   mVSP.TableBorder = tbNone
   
   
   tmpstr = "|            ได้ตรวจรับสิ่งของตามรายการข้างบนนี้ถูกต้อง|" & _
      "ลงชื่อ................................................................................ผู้อนุมัติ;"
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   tmpstr = "ลงชื่อ.............................................................................ผู้ตรวจทาน|" & _
      "          ยกเว้นตามรายการที่..............................................................|" & _
      "    (.....................................................................................);"
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
      
   tmpstr = "ลงชื่อ............................................................................ผู้ลงบัญชีจ่าย|" & _
      "ลงชื่อ........................................................................เจ้าหน้าที่พัสดุ|" & _
      "    รับรองว่ารายการตามที่แจ้งข้างบนนี้ถูกต้องแล้ว;"
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   tmpstr = "      (.............................................................................)|" & _
      "      (.............................................................................)|" & _
      "เมื่อวันที่.............................................................................;"
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   tmpstr = "วันที่.............................................................................|" & _
      "วันที่.............................................................................|" & _
      "ลงชื่อ.............................................................................;"
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   tmpstr = "ลงชื่อ............................................................................ผู้ส่งมอบ|" & _
      "ลงชื่อ.............................................................................หัวหน้าพัสดุ|" & _
      "     (.............................................................................);"
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   tmpstr = "      (.............................................................................)|" & _
      "      (.............................................................................)|" & _
      "ตำแหน่ง.............................................................................;"
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   tmpstr = "วันที่..............................................................................|" & _
      "วันที่.............................................................................|" & _
      "                            (หัวหน้าหน่วยงาน);"
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
         
   mVSP.MarginBottom = mb
   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb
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
Dim CurY2 As Long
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
   
   tmpstr = "|||||{\fs22\พ. 1-26};"
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol())
   
   CurY1 = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(1) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดบนเลขที่
   tmpstr = "เลขที่|" & DOC_NO & "||{\fs30\b ใบส่งพัสดุและโอนย้ายเครื่องจักร - ยานพาหนะ}||{\fs22\ กรมทางหลวง};"
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol())
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(1) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY1, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้ายเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY1, mVSP.MarginLeft + mCol(0), mVSP.currentY) 'ปิดกลางเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), CurY1, mVSP.MarginLeft + mCol(1), mVSP.currentY) 'ปิดขวาเลขที่
   
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(2), mVSP.currentY, mVSP.MarginLeft + mCol(3), mVSP.currentY) 'เส้นปิดบนอ้างถึง|เลขที่
   CurY2 = mVSP.currentY
   tmpstr = "ประเภทการโอนย้าย|อ้างถึง|เลขที่|วันที่|เดือน|พ.ศ.||{\fs22\ เริ่มใช้ 19 ธ.ค. 2545};"
   Call mVSP.AddTable(FRMT_REPORT2, "", tmpstr, mCol())
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), mVSP.currentY, mCol(5) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
      
   CurY3 = mVSP.currentY
   'tmpstr = "พัสดุ|เครื่องจักร|หมายเลขเครื่องจักร||ใบเบิก|||;"
    tmpstr = "พัสดุ|เครื่องจักร|หมายเลขเครื่องจักร||ใบเบิก|||||||;"
   Call mVSP.AddTable(FRMT_REPORT3, "", tmpstr, mCol())
      
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY3, mCol(2) + mVSP.MarginLeft, CurY3) 'เส้นปิดบนพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
      
   CurY4 = mVSP.currentY
    tmpstr = "|/|" & DOH_NO & "||ใบสั่งซื้อ/จ้าง||||||   แผ่นที่ 1|ของ 1 แผ่น;"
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
   tmpstr = "|หน่วยงาน|รหัส||เอกสารอื่น||||||สำเนาฉบับที่|;"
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
   tmpstr = "จาก|" & TRANS_NAME & "|" & TRANS_ORG & "||ใบส่งของผู้ขาย||||||งวด||วันที่|เดือน|พ.ศ.;"
   Call mVSP.AddTable(FRMT_REPORT5, "", tmpstr, mCol(), , , , , False)
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY6 + 20, mVSP.MarginLeft + mCol(14), CurY6 + 20) 'ปิดบนวันที่|เดือน
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), mVSP.currentY, mVSP.MarginLeft + mCol(14), mVSP.currentY) 'ปิดกลางวันที่|เดือน
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY6 + 20, mVSP.MarginLeft + mCol(10), CurY6 + 20) 'ปิดบนงวด
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY, mVSP.MarginLeft + mCol(10), mVSP.currentY)   'ปิดกลางงวด
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างจาก|แขวงการทาง
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
   
   CurY7 = mVSP.currentY
   tmpstr = "ถึง|" & REC_NAME & "|" & REC_ORG & "||ชื่อผู้ขาย||||||" & PAYMENT_PERIOD & "||" & ChangeFullDate(DOC_DATE)
                                                  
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
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), CurY2, mVSP.MarginLeft + mCol(3), mVSP.currentY) 'เส้นปิดซ้าย1อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(4), CurY2, mVSP.MarginLeft + mCol(4), mVSP.currentY) 'เส้นปิดซ้าย2อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(5), CurY2, mVSP.MarginLeft + mCol(5), mVSP.currentY) 'เส้นปิดซ้าย3อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(6), CurY2, mVSP.MarginLeft + mCol(6), mVSP.currentY) 'เส้นปิดซ้าย4อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(7), CurY2, mVSP.MarginLeft + mCol(7), mVSP.currentY) 'เส้นปิดซ้าย5อ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(8), CurY2, mVSP.MarginLeft + mCol(8), mVSP.currentY) 'เส้นปิดซ้าย6อ้างถึง|เลขที่
   
   mVSP.FreeLine
   Call mVSP.AddTable(FRMT_REPORT6, "", "สิ่งของตามรายการที่ปรากฏได้จัดส่งและโอนย้ายมาอยู่ในความรับผิดชอบของท่านดังรายละเอียดต่อไปนี้|;", mCol())
   
   mVSP.FreeLine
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
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = 12
   mVSP.FontBold = False
   
   curY = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)  'เส้นปิดบน
   tmpstr = "ลำดับ|จำนวน|หน่วย|รหัส|หมายเลขพัสดุ|รายการ|ราคา;"
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())

   tmpstr = "ที่||นับ|ยี่ห้อ|||(บาท);"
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

Private Function GetData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RecordCount As Long
Dim i As Long
Dim pData() As String
Dim strprint As String
   GetData = False

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CONST_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", m_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   DOC_NO = m_DOC_NO 'gSASc.SASDGetValue(rcode, "TRANS_ID")
   DOC_DATE = gSASc.SASDGetValue(rcode, "DOC_DATE")
   PAYMENT_PERIOD = GetPeriod(modDate.EngDate(DOC_DATE))
   DOH_NO = Format_Machine(gSASc.SASDGetValue(rcode, "DOH_NO"))
   TRANS_ORG = Format_Org(gSASc.SASDGetValue(rcode, "TRANS_ORG"))
   TRANS_NAME = gSASc.SASDGetValue(rcode, "TRANS_NAME")
   REC_ORG = Format_Org(gSASc.SASDGetValue(rcode, "REC_ORG"))
   REC_NAME = gSASc.SASDGetValue(rcode, "REC_NAME")
   

   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Public Function ShowData() As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long
Dim NowTypeId As Long
Dim NextTypeId As Long
Dim tmpstr As String
Dim lngTemp As Long
Dim i As Long
Dim n As Long
   mVSP.Orientation = orLandscape
   mVSP.FontName = G_FONTNAMETOP
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = c_MB_Data
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbAll
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
'   RecordCount = mAgrd.ItemCount
   
   mVSP.StartDoc (True)
      
      For n = 1 To 9
         Call mVSP.AddTable(FRMT_DATA, "", "||||||;", mCol())
      Next n
      mVSP.FreeLine
   mVSP.EndDoc
   ShowData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
Private Function aPipe(aData As Variant, Optional pformat As String) As String
Dim pData As String
      If pformat <> "" Then
         pData = Format$(aData, pformat)
      Else
         pData = aData
      End If
      aPipe = pData & "|"
End Function
Public Function N02Dash(pString As Variant, Optional pformat As String, Optional ReplaceStr As String = "-") As String
On Error GoTo ErrHandle
   If val(Replace(pString, ",", "")) = 0 Then
      N02Dash = ReplaceStr
   Else
      If Len(pformat) > 0 Then
         N02Dash = Format$(pString, pformat)
      Else
         N02Dash = pString
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Function
Private Function ChangeDate(pDate As String) As String
   If val(Left$(pDate, 4)) <> 0 Then
      ChangeDate = "|" & val(Mid$(pDate, 9, 2)) & "|" & ShortMonthTH(val(Mid$(pDate, 6, 2))) & "|" & val(Left$(pDate, 4)) + 543 & "|"
   Else
      ChangeDate = "||||"
   End If
End Function

Private Function ChangeFullDate(pDate As String) As String
   If val(Left$(pDate, 4)) + 543 > 0 Then
      ChangeFullDate = val(Mid$(pDate, 9, 2)) & "|" & LongMonthTH(val(Mid$(pDate, 6, 2))) & "|" & val(Left$(pDate, 4)) + 543 & ";"
   Else
      ChangeFullDate = "||;"
   End If
End Function

Private Sub Cal_all_page()
On Error GoTo ErrHandle
   
   If (mAgrd.ItemCount Mod Totalrow_per_Page) = 0 Then
      lngAllpage = mAgrd.ItemCount / Totalrow_per_Page
   Else
      lngAllpage = mAgrd.ItemCount / Totalrow_per_Page
      If Right(Format(lngAllpage, "##0.##"), 3) < 0.5 Then
         lngAllpage = CLng(lngAllpage + 1)
      End If
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_all_page")
   Err.Raise gErrhandler.LastErrNo, "Cal_all_page", gErrhandler.LastErrMsg
End Sub
