VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF701"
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
Private Const MODULE_NAME As String = "clsRptEMSF701"
Private Const FRMT_REPORT1 = "<5|<18|^6|^43|^8|<20" & VSP_NEW_LINE
Private Const FRMT_REPORT2 = "^29|^8|^20|^5|^5|^5|^8|<20" & VSP_NEW_LINE
Private Const FRMT_REPORT3 = "^5|^9|^13|^2|<8|<20|^5|^5|^5|^8|<10|<10" & VSP_NEW_LINE
Private Const FRMT_REPORT4 = "<3|^19|^5|^2|<8|<20|^5|^5|^5|^8|^10|^10" & VSP_NEW_LINE
Private Const FRMT_REPORT5 = "<3|<~19|^5|^2|<8|<20|^5|^5|^5|^1|^6|^1|^6|^8|^6" & VSP_NEW_LINE
Private Const FRMT_REPORT6 = "^100|" & VSP_NEW_LINE

Private Const FRMT_TABLE1 = "^6|^8|^7|^7|^12|^50|^10" & VSP_NEW_LINE
Private Const FRMT_DATA = "^6|>8|^7|^7|<12|<50|>10" & VSP_NEW_LINE

Private Const FRMT_ENDPAGE = "<33|<34|<33" & VSP_NEW_LINE

Private mAgrd As CGrdArray

Private Const c_MB_Footer = 700
Private Const c_MB_Data = 3500
Private DOC_NO As String
Private doc_date As String
Private PAYMENT_PERIOD As String
Private F020_NO As String
Private F020_DATE As String
Private F128_NO As String
Private F128_DATE As String
Private REF_DOC_NO As String
Private REF_DOC_DATE As String
Private INV_DOC_NO As String
Private INV_DOC_DATE As String
Private SUPPLIER_NAME As String
Private FLAG_REC As String
Private mAuditName As String
Private mAuditPosition As String
Private mAuditDate As String
Private mAccName As String
Private mAccPosition As String
Private mAccDate As String
Private mSenderName As String
Private mSenderPosition As String
Private mSenderDate As String
Private mStoreName As String
Private mStorePosition As String
Private mStoreDate As String
Private mHeadStoreName As String
Private mHeadStorePosition As String
Private mHeadStoreDate As String
Private mApprName As String
Private mApprPosition As String
Private mApprDate As String
Private mHeadOffName As String
Private mHeadOffPosition As String
Private mHeadOffDate As String
Private mRemark As String
Private mDohNo As String

Private FROM_ORG_CODE As String
Private FROM_ORG_NAME As String
Private TO_ORG_CODE As String
Private TO_ORG_NAME As String
Private E8_DOC_NO As String
Private E8_DOC_DATE As String

Private Const C_Column = 14
Private Const trans_id = 0
Private Const PART_ID = 1
Private Const PART_CODE = 2
Private Const PART_NAME = 3
Private Const MAKE_ID = 4
Private Const MAKE_CODE = 5
Private Const MAKE_NAME = 6
Private Const UNIT_ID = 7
Private Const UNIT_CODE = 8
Private Const UNIT_SHORT_NAME = 9
Private Const QUANTITY = 10
Private Const PRICE = 11
Private Const TRANS_ORDER_N = 12
Private Const TOTAL_PRICE = 13

Private mFlagDataComplete As Boolean
Private mTotalPrice As Double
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
   Set mAgrd = New CGrdArray
   Call mAgrd.Init(C_Column)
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

   Dim strprint As String
   Dim strformat As String
   Dim mLastY As Double
   Dim fb As Boolean
   Dim fz As Long
   Dim tb As Long
   Dim pw As Long
   Dim mb As Long
   
   With mVSP
      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      mb = .MarginBottom
         
      .FontBold = False
      .FontSize = 12
      .MarginBottom = c_MB_Footer
      .TableBorder = tbNone
      
      If mFlagDataComplete Then
         .TableBorder = tbAll
         strformat = "^6|>8|<7|^7|<12|<50|^10" & VSP_NEW_LINE
         If mTotalPrice > 0 Then
            strprint = "|||||รวม " & mAgrd.ItemCount & " รายการ   ( " & ConvertBathtoString(mTotalPrice) & " )|" & VSP_NEW_LINE
         Else
            strprint = "|||||รวม " & mAgrd.ItemCount & " รายการ|" & VSP_NEW_LINE
         End If
         Call mVSP.AddTable(strformat, "", strprint, mCol)
      End If
      
      .TableBorder = tbNone
      .FreeLine
      
      strformat = "^33|^34|^4|>4|^20|<5" & VSP_NEW_LINE
      strprint = "|ได้ตรวจรับสิ่งของตามรายการข้างบนนี้ถูกต้อง||ลงชื่อ||ผู้อนุมัติ" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      .penStyle = psSolid
      .currentY = mLastY
      
      strformat = "^1|>4|^20|<6|^2|^5|>10|^15|^4|^4|>4|^20|<5" & VSP_NEW_LINE
      strprint = "|ลงชื่อ||ผู้ตรวจทาน|||ยกเว้นตามรายการที่||||(|" & mApprName & "|)" & VSP_NEW_LINE
      Call mVSP.AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 8, 8)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 12, 12)
      .penStyle = psSolid
      .currentY = mLastY
      
      strformat = "^1|>4|^20|<8|>6|^20|<8|^3|^30" & VSP_NEW_LINE
      strprint = "|ลงชื่อ||ผู้ลงบัญชีจ่าย|ลงชื่อ||เจ้าหน้าที่พัสดุ||รับรองว่ารายการตามที่แจ้งข้างบนนี้ถูกต้องแล้ว" & VSP_NEW_LINE
      Call mVSP.AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 6, 6)
      .penStyle = psSolid
      .currentY = mLastY
      
      strformat = ">5|^20|<8|>6|^20|<8|>8|^20|^5" & VSP_NEW_LINE
      strprint = "(|" & mAccName & "|)|(|" & mStoreName & "|)|เมื่อวันที่|" & mApprDate & "|" & VSP_NEW_LINE
      Call mVSP.AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 8, 8)
      .penStyle = psSolid
      .currentY = mLastY
      
      strformat = ">5|^20|<8|>6|^20|<8|>8|^20|<5" & VSP_NEW_LINE
      strprint = "วันที่|" & mAccDate & "||วันที่|" & mStoreDate & "||ลงชื่อ||" & VSP_NEW_LINE
      Call mVSP.AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 8, 8)
      .penStyle = psSolid
      .currentY = mLastY
      
      strformat = ">5|^20|<8|>6|^20|<8|>8|^20|<5" & VSP_NEW_LINE
      strprint = "ลงชื่อ||ผู้ส่งมอบ|ลงชื่อ||หัวหน้าพัสดุ|(|" & mHeadOffName & "|)" & VSP_NEW_LINE
      Call mVSP.AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 8, 8)
      .penStyle = psSolid
      .currentY = mLastY
      
      strformat = ">5|^20|<8|>6|^20|<8|>8|^20|<5" & VSP_NEW_LINE
      strprint = "(|" & mSenderName & "|)|(|" & mHeadStoreName & "|)|ตำแหน่ง|" & mHeadOffPosition & "|" & VSP_NEW_LINE
      Call mVSP.AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 8, 8)
      .penStyle = psSolid
      .currentY = mLastY
      
      strformat = ">5|^20|<8|>6|^20|<8|>8|^20|<5" & VSP_NEW_LINE
      strprint = "วันที่|" & mSenderDate & "||วันที่|" & mHeadStoreDate & "|||(หัวหน้าหน่วยงาน)|" & VSP_NEW_LINE
      Call mVSP.AddTable(strformat, "", strprint, mCol())
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      .penStyle = psSolid
      .currentY = mLastY
            
      .MarginBottom = mb
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
      
   End With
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
   
   tmpstr = "|||||{\fs22\พ. 1-26}" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol())
   
   CurY1 = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(1) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดบนเลขที่
   tmpstr = "เลขที่|" & DOC_NO & "||{\fs30\b ใบส่งพัสดุและโอนย้ายเครื่องจักรกล - ยานพาหนะ}||{\fs22\ กรมทางหลวง}" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol())
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(1) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY1, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้ายเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY1, mVSP.MarginLeft + mCol(0), mVSP.currentY) 'ปิดกลางเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), CurY1, mVSP.MarginLeft + mCol(1), mVSP.currentY) 'ปิดขวาเลขที่
   
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(2), mVSP.currentY, mVSP.MarginLeft + mCol(3), mVSP.currentY) 'เส้นปิดบนอ้างถึง|เลขที่
   CurY2 = mVSP.currentY
   tmpstr = "ประเภทการโอนย้าย|อ้างถึง|เลขที่|วันที่|เดือน|พ.ศ.||{\fs22\ เริ่มใช้ 19 ธ.ค. 2545}" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT2, "", tmpstr, mCol())
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), mVSP.currentY, mCol(5) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
      
   CurY3 = mVSP.currentY
   tmpstr = "พัสดุ|เครื่องจักรกล|หมายเลขเครื่องจักรกล||ใบเบิก|" & F020_NO & _
      ChangeDate(F020_DATE) & "||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT3, "", tmpstr, mCol())
      
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY3, mCol(2) + mVSP.MarginLeft, CurY3) 'เส้นปิดบนพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
      
   CurY4 = mVSP.currentY
   tmpstr = "/||" & mDohNo & "||ใบสั่งซื้อ/จ้าง|" & F128_NO & ChangeDate(F128_DATE) & "|   แผ่นที่ " & _
      mVSP.CurrentPage & "|ของ " & (mAgrd.ItemCount \ 10) + 1 & " แผ่น" & VSP_NEW_LINE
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
   If m_FORM_NUMBER = "EMSS729" Then
      tmpstr = "|ศูนย์เครื่องจักรกล|รหัส||เอกสารอื่น|" & E8_DOC_NO & ChangeDate(E8_DOC_DATE) & _
      "|สำเนาฉบับที่|" & VSP_NEW_LINE
   Else
   tmpstr = "|ศูนย์เครื่องจักรกล|รหัส||เอกสารอื่น|" & REF_DOC_NO & ChangeDate(REF_DOC_DATE) & _
      "|สำเนาฉบับที่|" & VSP_NEW_LINE
   End If
   Call mVSP.AddTable(FRMT_REPORT4, "", tmpstr, mCol())
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY5 + 20, mVSP.MarginLeft + mCol(11), CurY5 + 20) 'เส้นปิดบนสำเนาฉบับที่|
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY - 20, mVSP.MarginLeft + mCol(11), mVSP.currentY - 20) 'เส้นล่างบนสำเนาฉบับที่|
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY5 + 20, mVSP.MarginLeft + mCol(9), mVSP.currentY - 20) 'เส้นปิดซ้ายสำเนาฉบับที่|
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(10), CurY5 + 20, mVSP.MarginLeft + mCol(10), mVSP.currentY - 20) 'เส้นปิดกลางสำเนาฉบับที่|
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY5 + 20, mVSP.MarginLeft + mCol(11), mVSP.currentY - 20) 'เส้นปิดขวาสำเนาฉบับที่|
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY5 + 20, mCol(2) + mVSP.MarginLeft, CurY5 + 20) 'เส้นปิดบนหน่วยงาน|รหัส
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างหน่วยงาน|รหัส
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
   
'   Call DrawLineHorizonSpecial(mvsp, mcol , FRMT_REPORT5,
      
   CurY6 = mVSP.currentY
   tmpstr = "จาก|" & FROM_ORG_NAME & "|" & FROM_ORG_CODE & "||ใบส่งของผู้ขาย|" & INV_DOC_NO & _
      ChangeDate(INV_DOC_DATE) & "|งวด||วันที่|เดือน|พ.ศ." & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT5, "", tmpstr, mCol(), , , , , False, True)
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY6 + 20, mVSP.MarginLeft + mCol(14), CurY6 + 20) 'ปิดบนวันที่|เดือน
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), mVSP.currentY, mVSP.MarginLeft + mCol(14), mVSP.currentY) 'ปิดกลางวันที่|เดือน
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY6 + 20, mVSP.MarginLeft + mCol(10), CurY6 + 20) 'ปิดบนงวด
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY, mVSP.MarginLeft + mCol(10), mVSP.currentY)   'ปิดกลางงวด
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างจาก|แขวงการทาง
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
   
   CurY7 = mVSP.currentY
   If m_FORM_NUMBER = "EMSS729" Then
      TO_ORG_NAME = ""
      TO_ORG_CODE = ""
   End If
   tmpstr = "ถึง|" & TO_ORG_NAME & "|" & TO_ORG_CODE & "||ชื่อผู้ขาย|" & SUPPLIER_NAME & _
      "|||||" & PAYMENT_PERIOD & "||" & ChangeFullDate(doc_date)
   Call mVSP.AddTable(FRMT_REPORT5, "", tmpstr, mCol(), , , , , False, True)
   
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
   Call mVSP.AddTable(FRMT_REPORT6, "", "สิ่งของตามรายการที่ปรากฏได้จัดส่งและโอนย้ายมาอยู่ในความรับผิดชอบของท่านดังรายละเอียดต่อไปนี้|" & VSP_NEW_LINE, mCol())
   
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

Private Function GetData(Optional Errcode As Long) As Boolean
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

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", m_DOC_NO) Then
      GoTo BEFORE_EXIT
   End If
   If m_SERVICE_OPTION = "F" Then
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", m_SERVICE_OPTION) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If m_FORM_NUMBER = "EMSS716" Then
       If Not CallService(gSASc, "E7_GetTransPro", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ElseIf m_FORM_NUMBER = "EMSS704" Then
      If Not SASDAddVar(gSASc, pSASD, "TRANS_TYPE", "P") Then GoTo BEFORE_EXIT
      If Not CallService(gSASc, "E7_GetTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ElseIf m_FORM_NUMBER = "EMSS729" Then
      If Not SASDAddVar(gSASc, pSASD, "TRANS_TYPE", "D") Then GoTo BEFORE_EXIT
      If Not CallService(gSASc, "E7_GetTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   End If

   
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   DOC_NO = gSASc.SASDGetValue(rcode, "DOC_NO")
   doc_date = gSASc.SASDGetValue(rcode, "DOC_DATE")
   PAYMENT_PERIOD = gSASc.SASDGetValue(rcode, "PAYMENT_PERIOD")
   F020_NO = gSASc.SASDGetValue(rcode, "F020_NO")
   F020_DATE = gSASc.SASDGetValue(rcode, "F020_DATE")
   F128_NO = gSASc.SASDGetValue(rcode, "F128_NO")
   F128_DATE = gSASc.SASDGetValue(rcode, "F128_DATE")
   REF_DOC_NO = gSASc.SASDGetValue(rcode, "REF_DOC_NO")
   REF_DOC_DATE = gSASc.SASDGetValue(rcode, "REF_DOC_DATE")
   INV_DOC_NO = gSASc.SASDGetValue(rcode, "INV_DOC_NO")
   INV_DOC_DATE = gSASc.SASDGetValue(rcode, "INV_DOC_DATE")
   FROM_ORG_CODE = gSASc.SASDGetValue(rcode, "FROM_ORG_CODE")
   FROM_ORG_NAME = gSASc.SASDGetValue(rcode, "FROM_ORG_NAME")
   TO_ORG_CODE = gSASc.SASDGetValue(rcode, "TO_ORG_CODE")
   TO_ORG_NAME = gSASc.SASDGetValue(rcode, "TO_ORG_NAME")
   SUPPLIER_NAME = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
   FLAG_REC = SASDGetValue(gSASc, rcode, "FLAG_REC")
   mRemark = SASDGetValue(gSASc, rcode, "REMARK")
   mRemark = SmartIIf(Len(mRemark) = 0, "", "หมายเหตุ : " & mRemark)
   mDohNo = SASDGetValue(gSASc, rcode, "DOH_NO")
   mDohNo = SmartIIf(Len(mDohNo) = 0, "", Format_Machine(mDohNo))
   
   mAuditName = SASDGetValue(gSASc, rcode, "P126_AUDIT_NAME")
   mAuditPosition = SASDGetValue(gSASc, rcode, "P126_AUDIT_POS")
   mAuditDate = ThaiDate(SASDGetValue(gSASc, rcode, "P126_AUDIT_DATE"))
   mAccName = SASDGetValue(gSASc, rcode, "P126_ACC_NAME")
   mAccPosition = SASDGetValue(gSASc, rcode, "P126_ACC_POS")
   mAccDate = ThaiDate(SASDGetValue(gSASc, rcode, "P126_ACC_DATE"))
   mSenderName = SASDGetValue(gSASc, rcode, "P126_SENDER_NAME")
   mSenderPosition = SASDGetValue(gSASc, rcode, "P126_SENDER_POS")
   mSenderDate = ThaiDate(SASDGetValue(gSASc, rcode, "P126_SENDER_DATE"))
   mStoreName = SASDGetValue(gSASc, rcode, "P126_STORE_NAME")
   mStorePosition = SASDGetValue(gSASc, rcode, "P126_STORE_POS")
   mStoreDate = ThaiDate(SASDGetValue(gSASc, rcode, "P126_STORE_DATE"))
   mHeadStoreName = SASDGetValue(gSASc, rcode, "P126_HEAD_STORE_NAME")
   mHeadStorePosition = SASDGetValue(gSASc, rcode, "P126_HEAD_STORE_POS")
   mHeadStoreDate = ThaiDate(SASDGetValue(gSASc, rcode, "P126_HEAD_STORE_DATE"))
   mApprName = SASDGetValue(gSASc, rcode, "P126_APPR_NAME")
   mApprPosition = SASDGetValue(gSASc, rcode, "P126_APPR_POS")
   mApprDate = ThaiDate(SASDGetValue(gSASc, rcode, "P126_APPR_DATE"))
   mHeadOffName = SASDGetValue(gSASc, rcode, "P126_HEAD_OFF_NAME")
   mHeadOffPosition = SASDGetValue(gSASc, rcode, "P126_HEAD_OFF_POS")
   mHeadOffDate = ThaiDate(SASDGetValue(gSASc, rcode, "P126_HEAD_OFF_DATE"))
   
   
   If m_FORM_NUMBER = "EMSS729" Then
      E8_DOC_NO = gSASc.SASDGetValue(rcode, "E8_DOC_NO")
      E8_DOC_DATE = gSASc.SASDGetValue(rcode, "E8_DOC_DATE")
   End If
   
   RecordCount = val(gSASc.SASDGetValue(rcode, ROW_COUNT))
   If RecordCount > 0 Then
      ReDim pData(0 To C_Column - 1)
   End If
   For i = 0 To RecordCount - 1
   
      Call GetData_Record_Array(gSASc, rcode, pData, i)


      Call mAgrd.Add(pData)
   Next i
   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


'Public Function ShowData() As Boolean
'On Error GoTo ErrHandle
'Dim RecordCount As Long
'Dim NowTypeId As Long
'Dim NextTypeId As Long
'Dim tmpstr As String
'Dim lngTemp As Long
'Dim i As Long
'Dim n As Long
'   mVSP.Orientation = orLandscape
'   mVSP.FontName = G_FONTNAMETOP
'   mVSP.MarginLeft = 600
'   mVSP.MarginRight = 600
'   mVSP.MarginBottom = c_MB_Data
'   mVSP.MarginTop = 600
'   mVSP.FontSize = 12
'   mVSP.TableBorder = tbAll
'   If Not GetData Then
'      GoTo BEFORE_EXIT
'   End If
'   RecordCount = mAgrd.ItemCount
''   If RecordCount < 1 Then
''      Call MsgBox("ไม่พบข้อมูลตามเงื่อนไขที่ระบุ")
''      GoTo BEFORE_EXIT
''   End If
'   'Call Cal_all_page
'
'   mVSP.StartDoc
'      For n = 1 To lngAllpage
'
'         For i = 1 To Totalrow_per_Page
'            If ((i + lngTemp) <= RecordCount) Then
'               tmpstr = aPipe(i + lngTemp) & aPipe(mAgrd.data(i + lngTemp, QUANTITY)) & aPipe(mAgrd.data(i + lngTemp, UNIT_SHORT_NAME))
'               tmpstr = tmpstr & aPipe(mAgrd.data(i + lngTemp, MAKE_CODE)) & aPipe(mAgrd.data(i + lngTemp, PART_CODE))
'               tmpstr = tmpstr & aPipe(mAgrd.data(i + lngTemp, PART_NAME)) & Format$(mAgrd.data(i + lngTemp, PRICE), "#,##0.00") & "" & VSP_NEW_LINE
'               Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
'            Else
'               Call mVSP.AddTable(FRMT_DATA, "", "||||||" & VSP_NEW_LINE, mCol())
'            End If
'         Next i
'         lngTemp = lngTemp + Totalrow_per_Page
'         If n < lngAllpage Then
'            Call mVSP_EndPage
'            Call mVSP_NewPage
'         End If
'      Next n
'
'   mVSP.EndDoc
'   ShowData = True
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
'   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
'End Function


Public Function ShowData() As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long
Dim NowTypeId As Long
Dim NextTypeId As Long
Dim tmpstr As String
Dim lngTemp As Long
Dim i As Long
Dim n As Long
Dim a As Long
Dim pUnitPrice As Double
Dim strformat As String
Dim strprint As String
Dim retData() As String
Dim blnNewPageEx As Boolean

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
   RecordCount = mAgrd.ItemCount
   mTotalPrice = 0
'   If RecordCount < 1 Then
'      Call MsgBox("ไม่พบข้อมูลตามเงื่อนไขที่ระบุ")
'      GoTo BEFORE_EXIT
'   End If
   'Call Cal_all_page

   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc (True)
      
      For i = 1 To RecordCount
         If (i - 1 Mod Totalrow_per_Page = 0 And i <> 1) Then
            mVSP.NewPage
         ElseIf i Mod Totalrow_per_Page > 8 And i = RecordCount Then
            mVSP.NewPage
            blnNewPageEx = True
         End If
         tmpstr = aPipe(i) & aPipe(mAgrd.data(i, QUANTITY)) & aPipe(mAgrd.data(i, UNIT_SHORT_NAME))
         tmpstr = tmpstr & aPipe(mAgrd.data(i, MAKE_CODE)) & aPipe(mAgrd.data(i, PART_CODE))
         If GetLenght(mAgrd(i, PRICE)) > 0 And GetLenght(mAgrd(i, QUANTITY)) > 0 Then
            pUnitPrice = CDbl(mAgrd(i, PRICE)) / CDbl(mAgrd(i, QUANTITY))
         End If
         
         If m_FORM_NUMBER = "EMSS704" Or m_FORM_NUMBER = "EMSS716" Then
            If FLAG_REC <> "O" Then
               tmpstr = tmpstr & aPipe(mAgrd.data(i, PART_NAME) & " (หน่วยละ " & Format_Number(pUnitPrice) & " บาท)") & Format_Number(mAgrd.data(i, PRICE)) & "" & VSP_NEW_LINE
               If Len(mAgrd(i, PRICE)) <> 0 Then
                  mTotalPrice = mTotalPrice + CDbl(mAgrd(i, PRICE))
               End If
            Else
               tmpstr = tmpstr & aPipe(mAgrd.data(i, PART_NAME)) & "" & VSP_NEW_LINE
            End If
         Else
            tmpstr = tmpstr & aPipe(mAgrd.data(i, PART_NAME)) & Format_Number(mAgrd.data(i, TOTAL_PRICE)) & "" & VSP_NEW_LINE
            If Len(mAgrd(i, TOTAL_PRICE)) <> 0 Then
               mTotalPrice = mTotalPrice + CDbl(mAgrd(i, TOTAL_PRICE))
            End If
         End If
         Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
      Next i
      
      If blnNewPageEx Then
         i = i + 2
      End If
      
      If Len(mRemark) <> 0 Then
         '      ^6|>8|<7|^7|<12|<50|>10;
         tmpstr = "||||||" & VSP_NEW_LINE
         Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol)
         i = i + 1
         
         Call CalText(mVSP, FRMT_DATA, mRemark, 6, retData)
         If UBound(retData) >= 0 Then
            For a = 0 To UBound(retData)
               tmpstr = "|||||" & retData(a) & "|" & VSP_NEW_LINE
               Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
               i = i + 1
            Next a
         End If
      End If
      
      If ((i - 1) Mod Totalrow_per_Page) > 0 Then
         For n = 1 To (Totalrow_per_Page - ((i - 1) Mod Totalrow_per_Page) - 1)
            Call mVSP.AddTable(FRMT_DATA, "", "||||||" & VSP_NEW_LINE, mCol())
         Next n
      End If
      
      mFlagDataComplete = True
      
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
      ChangeDate = "|" & val(mID$(pDate, 9, 2)) & "|" & ShortMonthTH(val(mID$(pDate, 6, 2))) & "|" & val(Left$(pDate, 4)) + 543 & "|"
   Else
      ChangeDate = "||||"
   End If
End Function

Private Function ChangeFullDate(pDate As String) As String
   If val(Left$(pDate, 4)) + 543 > 0 Then
      ChangeFullDate = val(mID$(pDate, 9, 2)) & "|" & LongMonthTH(val(mID$(pDate, 6, 2))) & "|" & val(Left$(pDate, 4)) + 543 & "" & VSP_NEW_LINE
   Else
      ChangeFullDate = "||" & VSP_NEW_LINE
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
