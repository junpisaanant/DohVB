VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR853"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR853"
Private Const SCREEN_ID As String = "EMSR853"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long

Private Const FRMT_REPORT1 = "<5|<18|^6|^43|^8|<20" & VSP_NEW_LINE
Private Const FRMT_REPORT2 = "^29|^8|^20|^5|^5|^5|^8|<20" & VSP_NEW_LINE
Private Const FRMT_REPORT3 = "^5|^9|^13|^2|<8|<20|^5|^5|^5|^8|^10|^10" & VSP_NEW_LINE
Private Const FRMT_REPORT4 = "<5|^16|^6|^2|<8|<20|^5|^5|^5|^8|^10|^10" & VSP_NEW_LINE
Private Const FRMT_REPORT5 = "<5|~<16|^6|^2|<8|<20|^5|^5|^5|^1|^6|^1|^6|^8|^6" & VSP_NEW_LINE
Private Const FRMT_REPORT6 = "^100|" & VSP_NEW_LINE

Private Const FRMT_TABLE1 = "^6|^8|^7|^7|^12|^50|^10" & VSP_NEW_LINE
Private Const FRMT_DATA = "^6|>8|<7|^7|<12|<50|>10" & VSP_NEW_LINE

Private Const FRMT_ENDPAGE = "<33|<34|<33" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 18
Private Const CONST_NO = 0
Private Const CONST_TIMES_YEAR = 1 '  ครั้งที่ / ปี
Private Const CONST_DOH_NO = 2 '   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 3 ' รายละเอียดเครื่องจักรกล
Private Const CONST_ESTIMATE_VALUE = 4 ' ราคาประเมินตามสภาพที่เป็นจริง
Private Const CONST_PRESENT_VALUE = 5 ' ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ
Private Const CONST_PRICE_MIN = 6 '   ประเมินราคาขั้นต่ำ
Private Const CONST_PRICE_SALES = 7 ' ราคาขาย
Private Const CONST_REMARK = 8 ' หมายเหตุ
Private Const CONST_DISPOSAL_D_ID = 9 ' Id ของ DISPOSAL_D
Private Const CONST_DISPOSAL_ID = 10 ' Id ของ DISPOSAL
Private Const CONST_APPROVE_ID = 11 '  Id ของ APPROVE_ID
Private Const CONST_DOH_ID = 12 '   ID เครื่องจักรกล
Private Const CONST_JN2_ID = 13 '   ID ของ จน.2
Private Const CONST_P126_ID = 14
Private Const CONST_EQ_MAKE_NAME = 15
Private Const CONST_EQ_MODEL_NAME = 16
Private Const CONST_LICENSE_NUM = 17


Private mP126_DOC_NO As String
Private mP126_DOC_DATE As String
Private mDISPOSAL_METHOD_NAME As String
Private mDoc_No As String
Private mDoc_Date As String
Private mBIDDER_NAME As String
Private mCArray As CgrdArray

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

If Not mPara Is Nothing Then Set mPara = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
   Call mPara.Add(Item, Key)
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

Dim i As Long
For i = 1 To mPara.count
    mPara.Remove i
Next
Set mPara = Nothing
Set mPara = New Collection

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean

End Function

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

If mVSP Is Nothing Then GoTo BEFORE_EXIT
clsReport_Previews = preview_report(ErrCode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean

End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   Set mVSP = RHS
End Property






Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim dSumPrice As Double
Dim s As String
Dim i As Integer

   If Not GetData(ErrCode) Then GoTo BEFORE_EXIT

   mVSP.Orientation = orLandscape
   mVSP.FontName = G_FONTNAMETOP
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = 400
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbAll

   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   
   dSumPrice = 0
   For i = 1 To mCArray.ItemCount
      s = i
      s = s & "|1"
      s = s & "|คัน"
      s = s & "|"
      s = s & "|" & mCArray(i, CONST_DOH_NO)
      
      s = s & "|" & mCArray(i, CONST_DOH_NAME)
      If mCArray(i, CONST_EQ_MAKE_NAME) <> "" Then
         s = s & " ยี่ห้อ " & mCArray(i, CONST_EQ_MAKE_NAME)
      End If
      If mCArray(i, CONST_EQ_MODEL_NAME) <> "" Then
         s = s & " รุ่น " & mCArray(i, CONST_EQ_MODEL_NAME)
      End If
      If mCArray(i, CONST_LICENSE_NUM) <> "" Then
         s = s & " หมายเลขทะเบียน " & mCArray(i, CONST_LICENSE_NUM)
      End If
      
      s = s & "|" & mCArray(i, CONST_PRICE_SALES)
      s = s & VSP_NEW_LINE
      Call mVSP.AddTable(FRMT_DATA, "", s, mCol(), , , , , , True, , 2800)
      
      dSumPrice = dSumPrice + val(Replace$(mCArray(i, CONST_PRICE_SALES), ",", ""))
   Next
   s = "|||||รวม " & mCArray.ItemCount & " รายการ|" & Format$(dSumPrice, "#,##0.00") & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DATA, "", s, mCol(), , , , , , True, , 2800)

   mVSP.FreeLine
   
   mVSP.EndDoc
   
   preview_report = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Call PrintHeadReport
   Call PrintHeaderTable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   Call PrintEndReport
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeadReport()
On Error GoTo ErrHandle
Dim sDocNo As String
Dim sTransName As String
Dim sTransOrg As String
Dim sOtherDoc As String
Dim sPaymentPeriod As String
Dim tmpstr As String

Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim CurY1 As Long
Dim curY2 As Long
Dim CurY3 As Long
Dim CurY4 As Long
Dim CurY5 As Long
Dim CurY6 As Long
Dim CurY7 As Long
Dim CurY8 As Long
   
   sDocNo = mP126_DOC_NO
   sTransName = gUser.Org_Name
   sTransOrg = gUser.Org_Code
   sOtherDoc = mDISPOSAL_METHOD_NAME & " ที่ " & mDoc_No

   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   mVSP.TableBorder = tbNone
   mVSP.FontBold = False
   mVSP.FontSize = 12

   CurY1 = mVSP.currentY
   tmpstr = "เลขที่|" & sDocNo & "||{\fs30\b ใบส่งพัสดุและโอนย้ายเครื่องจักร - ยานพาหนะ}||{\fs22\ กรมทางหลวง}" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol())
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY1, mCol(1) + mVSP.MarginLeft, CurY1) 'เส้นปิดบนเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(1) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY1, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้ายเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY1, mVSP.MarginLeft + mCol(0), mVSP.currentY) 'ปิดกลางเลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), CurY1, mVSP.MarginLeft + mCol(1), mVSP.currentY) 'ปิดขวาเลขที่

   curY2 = mVSP.currentY
   tmpstr = "ประเภทการโอนย้าย|อ้างถึง|เลขที่|วันที่|เดือน|พ.ศ.||{\fs22\ เริ่มใช้ 19 ธ.ค. 2545}" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT2, "", tmpstr, mCol())
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), curY2, mCol(5) + mVSP.MarginLeft, curY2) 'เส้นปิดบนอ้างถึง|เลขที่
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), mVSP.currentY, mCol(5) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่

   CurY3 = mVSP.currentY
   tmpstr = "พัสดุ|เครื่องจักร|หมายเลขเครื่องจักร||ใบเบิก|||||||" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT3, "", tmpstr, mCol())
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY3, mCol(2) + mVSP.MarginLeft, CurY3) 'เส้นปิดบนพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่

   CurY4 = mVSP.currentY
   tmpstr = "|/|||ใบสั่งซื้อ/จ้าง||||||แผ่นที่|" & mVSP.CurrentPage & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT3, "", tmpstr, mCol())
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY - 20, mCol(2) + mVSP.MarginLeft, mVSP.currentY - 20) 'เส้นปิดล่างสุดพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY3, mVSP.MarginLeft, mVSP.currentY - 20) 'เส้นปิดซ้ายพัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), CurY3, mVSP.MarginLeft + mCol(0), mVSP.currentY - 20) 'เส้นปิด2พัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), CurY3, mVSP.MarginLeft + mCol(1), mVSP.currentY - 20) 'เส้นปิด3พัสดุ|เครื่องจักร
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(2), CurY3, mVSP.MarginLeft + mCol(2), mVSP.currentY - 20) 'เส้นปิด4พัสดุ|เครื่องจักร
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY4, mVSP.MarginLeft + mCol(11), CurY4) 'เส้นปิดบนแผ่นที่|ของ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY - 20, mVSP.MarginLeft + mCol(11), mVSP.currentY - 20) 'เส้นปิดล่างแผ่นที่|ของ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY4, mVSP.MarginLeft + mCol(9), mVSP.currentY - 20) 'เส้นปิดซ้ายแผ่นที่|ของ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(10), CurY4, mVSP.MarginLeft + mCol(10), mVSP.currentY - 20) 'เส้นปิดกลางแผ่นที่|ของ
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY4, mVSP.MarginLeft + mCol(11), mVSP.currentY - 20) 'เส้นปิดขวาแผ่นที่|ของ
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่

   CurY5 = mVSP.currentY
   tmpstr = "|หน่วยงาน|รหัส||เอกสารอื่น|" & sOtherDoc & "|" & ChangeShortDate(mDoc_Date) & "||สำเนาฉบับที่|" & VSP_NEW_LINE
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
   tmpstr = "จาก|" & sTransName & "|" & sTransOrg & "||ใบส่งของผู้ขาย||||||งวด||วันที่|เดือน|พ.ศ." & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_REPORT5, "", tmpstr, mCol(), , , , , False)
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), CurY6 + 20, mVSP.MarginLeft + mCol(14), CurY6 + 20) 'ปิดบนวันที่|เดือน
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(11), mVSP.currentY, mVSP.MarginLeft + mCol(14), mVSP.currentY) 'ปิดกลางวันที่|เดือน
   
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), CurY6 + 20, mVSP.MarginLeft + mCol(10), CurY6 + 20) 'ปิดบนงวด
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(9), mVSP.currentY, mVSP.MarginLeft + mCol(10), mVSP.currentY)   'ปิดกลางงวด
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mCol(2) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างจาก|แขวงการทาง
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mCol(8) + mVSP.MarginLeft, mVSP.currentY) 'เส้นปิดล่างอ้างถึง|เลขที่
   
   CurY7 = mVSP.currentY
   tmpstr = "ถึง|" & mBIDDER_NAME & "|||ชื่อผู้ขาย||||||" & sPaymentPeriod & "||" & ChangeFullDate(mP126_DOC_DATE) & VSP_NEW_LINE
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
Dim tmpstr As String

Dim CurY1 As Long
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long

   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = 12
   mVSP.FontBold = False
   
   CurY1 = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY1, mVSP.PageWidth - mVSP.MarginRight, CurY1)  'เส้นปิดบน
   tmpstr = "ลำดับ|จำนวน|หน่วย|รหัส|หมายเลขพัสดุ|รายการ|ราคา" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())

   tmpstr = "ที่||นับ|ยี่ห้อ|||(บาท)" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())

   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, CurY1, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, CurY1, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   
   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub

Private Sub PrintEndReport()
On Error GoTo ErrHandle
Dim tmpstr As String

Dim fb As Boolean
Dim fz As Long
Dim tb As Long

   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontBold = False
   mVSP.FontSize = 12
   mVSP.TableBorder = tbNone
   
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom - 2800

   tmpstr = "|            ได้ตรวจรับสิ่งของตามรายการข้างบนนี้ถูกต้อง|" & _
      "ลงชื่อ......................................................................ผู้อนุมัติ" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol(), , , , , , True, , , True)
   
   tmpstr = "ลงชื่อ.............................................................................ผู้ตรวจทาน|" & _
      "          ยกเว้นตามรายการที่..............................................................|" & _
      "    (.....................................................................................)" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol(), , , , , , True, , , True)
      
   tmpstr = "ลงชื่อ............................................................................ผู้ลงบัญชี|" & _
      "ลงชื่อ........................................................................เจ้าหน้าที่พัสดุ|" & _
      "    รับรองว่ารายการตามที่แจ้งข้างบนนี้ถูกต้องแล้ว" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol(), , , , , , True, , , True)
   
   tmpstr = "      (.............................................................................)|" & _
      "      (.............................................................................)|" & _
      "เมื่อวันที่............................................................................." & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol(), , , , , , True, , , True)
   
   tmpstr = "วันที่.............................................................................|" & _
      "วันที่.............................................................................|" & _
      "ลงชื่อ............................................................................." & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol(), , , , , , True, , , True)
   
   tmpstr = "ลงชื่อ............................................................................ผู้ส่งมอบ|" & _
      "ลงชื่อ.............................................................................หัวหน้าพัสดุ|" & _
      "     (.............................................................................)" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol(), , , , , , True, , , True)
   
   tmpstr = "      (.............................................................................)|" & _
      "      (.............................................................................)|" & _
      "ตำแหน่ง............................................................................." & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol(), , , , , , True, , , True)
   
   tmpstr = "วันที่..............................................................................|" & _
      "วันที่.............................................................................|" & _
      "                            (หัวหน้าหน่วยงาน)" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol(), , , , , , True, , , True)

   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadReport", gErrhandler.LastErrMsg
End Sub















Private Function GetData(Optional ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim in_P126_ID As String
Dim pInSASD As Long
Dim pOutSASD As Long
Dim mServiceName As String
Dim s As String
Dim i As Long
Dim r As Long
Dim n As Long

   in_P126_ID = mPara("P126_ID")

   pInSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pInSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pInSASD, "P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT
'   If Not AddEXtra_Var(gSASc, pInSASD) Then GoTo BEFORE_EXIT

   mServiceName = "E8_GetEQDisposal"
'   pOutSASD = gSASc.CallService(mServiceName, pInSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If

   s = gSaSc.SASDGetValue(pOutSASD, "RET_CODE")
   r = val(s)
   If r = RET_DATA_NOT_FOUND Then
      ErrCode = RET_DATA_NOT_FOUND
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ พ.1-26"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   If r >= RET_INVALID_NOT_NULL Then
      ErrCode = RET_INVALID_NOT_NULL
      s = gSaSc.SASDGetValue(pOutSASD, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   mP126_DOC_NO = gSaSc.SASDGetValue(pOutSASD, "P126_DOC_NO")
   mP126_DOC_DATE = gSaSc.SASDGetValue(pOutSASD, "P126_DOC_DATE")
   mDISPOSAL_METHOD_NAME = gSaSc.SASDGetValue(pOutSASD, "DISPOSAL_METHOD_NAME")
   mDoc_No = gSaSc.SASDGetValue(pOutSASD, "DOC_NO")
   mDoc_Date = gSaSc.SASDGetValue(pOutSASD, "DOC_DATE")
   mBIDDER_NAME = gSaSc.SASDGetValue(pOutSASD, "BIDDER_NAME")
   
   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   n = val(gSaSc.SASDGetValue(pOutSASD, "ROW_COUNT"))
   For i = 0 To n - 1
      pData(CONST_NO) = i + 1
      pData(CONST_DISPOSAL_D_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DISPOSAL_D_ID", i)
      pData(CONST_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DISPOSAL_ID", i)
      pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "APPROVE_ID", i)
      pData(CONST_TIMES_YEAR) = SASDGetValue_Array(gSaSc, pOutSASD, "TIMES_YEAR", i)
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DOH_ID", i)
      pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, pOutSASD, "DOH_NO", i))
      pData(CONST_DOH_NAME) = SASDGetValue_Array(gSaSc, pOutSASD, "DOH_NAME", i)
      pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "JN2_ID", i)
      pData(CONST_ESTIMATE_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "ESTIMATE_VALUE", i), 2, True)
      pData(CONST_PRICE_MIN) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_MIN", i), 2, True)
      pData(CONST_PRICE_SALES) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_SALES", i), 2, True)
      pData(CONST_REMARK) = SASDGetValue_Array(gSaSc, pOutSASD, "REMARK", i)
      pData(CONST_EQ_MAKE_NAME) = SASDGetValue_Array(gSaSc, pOutSASD, "EQ_MAKE_NAME", i)
      pData(CONST_EQ_MODEL_NAME) = SASDGetValue_Array(gSaSc, pOutSASD, "EQ_MODEL_NAME", i)
      pData(CONST_LICENSE_NUM) = SASDGetValue_Array(gSaSc, pOutSASD, "LICENSE_NUM", i)
      mCArray.Add pData
   Next

   GetData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function




Private Function ChangeFullDate(pDate As String) As String
   If Len(pDate) Then
      ChangeFullDate = val(Mid$(pDate, 9, 2)) & "|" & LongMonthTH(val(Mid$(pDate, 6, 2))) & "|" & val(Left$(pDate, 4)) + 543
   Else
      ChangeFullDate = "||"
   End If
End Function

Private Function ChangeShortDate(pDate As String) As String
   If Len(pDate) Then
      ChangeShortDate = val(Mid$(pDate, 9, 2)) & "|" & ShortMonthTH(val(Mid$(pDate, 6, 2))) & "|" & val(Left$(pDate, 4)) + 543
   Else
      ChangeShortDate = "||"
   End If
End Function
