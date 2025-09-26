VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS847 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "สำเนาอัตรากำลัง"
   ClientHeight    =   7065
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   6090
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   6090
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   225
      TabIndex        =   1
      Top             =   6615
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4410
      TabIndex        =   0
      Top             =   6615
      Width           =   1230
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6450
      Left            =   120
      TabIndex        =   2
      Top             =   45
      Width           =   5805
      _ExtentX        =   10239
      _ExtentY        =   11377
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS847.frx":0000
      FormatStyle(2)  =   "frmEMSS847.frx":015C
      FormatStyle(3)  =   "frmEMSS847.frx":020C
      FormatStyle(4)  =   "frmEMSS847.frx":02C0
      FormatStyle(5)  =   "frmEMSS847.frx":0398
      FormatStyle(6)  =   "frmEMSS847.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS847.frx":0530
   End
End
Attribute VB_Name = "frmEMSS847"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS847"
Private Const SCREEN_ID = "EMSS847"
Private Const TITLE_NAME = "บันทึกข้อมูลดัชนีสภาพฯ"

Dim mavarData() As Variant

Dim mRowCount As Long

Private Sub cmdChoose_Click()
   Unload Me
End Sub

Private Sub cmdEnd_Click()
   Unload Me
End Sub

Private Sub Form_Activate()
      frmEMSS847.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
End Sub

Private Sub Form_Load()
'   frmMain.lblScreenName.Caption = TITLE_NAME
'   cmdDate.Picture = LoadResPicture("CALENDAR", 0) 'ใส่รูปให้ปฏิทิน

   Call InitGrid1
End Sub

Private Sub GridEX1_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
    Values(1) = mavarData(1, RowIndex)
    Values(2) = mavarData(2, RowIndex)
End Sub

Private Sub InitGrid1()
'GridEX1.เครื่องตัดหญ้าแบบสะพาย
    Dim colNew As JSColumn

    Set colNew = GridEX1.Columns.Add("ระบบ", jgexText, , "") 'ระบบ
   colNew.Width = 600
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
    
    Set colNew = GridEX1.Columns.Add("รายละเอียด", jgexText, , "") 'รายละเอียด
    colNew.Width = 2500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignLeft
   
    Set colNew = GridEX1.Columns.Add("ดัชนีสภาพ", jgexText, , "") 'ดัชนี
    colNew.Width = 800
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
    Set colNew = GridEX1.Columns.Add("ประเภทการซ่อม", jgexText, , "") 'การซ่อม
    colNew.Width = 1200
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
    
    mRowCount = 62
    ReDim mavarData(1 To 4, 1 To mRowCount)
    'Filling the dataset
    mavarData(1, 1) = "000": mavarData(2, 1) = "ระบบคัชซีส์"
    mavarData(1, 2) = "": mavarData(2, 2) = "โครง"
    mavarData(1, 3) = "": mavarData(2, 3) = "ระบบสั่นสะเทือน หน้า,หลัง"
    
    mavarData(1, 4) = "010": mavarData(2, 4) = "ระบบส่งกำลัง"
    mavarData(1, 5) = "": mavarData(2, 5) = "เพลาขับเคลื่อน"
    mavarData(1, 6) = "": mavarData(2, 6) = "คลัช  และ ระยะฟรี"
    mavarData(1, 7) = "": mavarData(2, 7) = "กระปุกเกียร์/ทอร์ค"
    mavarData(1, 8) = "": mavarData(2, 8) = "เฟืองท้าย,หน้า,แทนเด้ม"
    
    mavarData(1, 9) = "020": mavarData(2, 9) = "ระบบเครื่องยนต์"
    mavarData(1, 10) = "": mavarData(2, 10) = "ระบบดูดอากาศ,กรอง,ท่อ"
    mavarData(1, 11) = "": mavarData(2, 11) = "ระบบระบายความร้อน"
    mavarData(1, 12) = "": mavarData(2, 12) = "ระบบไอเสีย"
    mavarData(1, 13) = "": mavarData(2, 13) = "ตัวเครื่อง"
    mavarData(1, 14) = "": mavarData(2, 14) = "เทอร์โบชาร์จ,โบลเออร์"
    mavarData(1, 15) = "": mavarData(2, 15) = "รอบเครื่อง,ควัน,เสียง ฯลฯ"

    mavarData(1, 16) = "030": mavarData(2, 16) = "ระบบไฟฟ้า"
    mavarData(1, 17) = "": mavarData(2, 17) = "ระบบประจุไฟ"
    mavarData(1, 18) = "": mavarData(2, 18) = "ระบบจุดระเบิด"
    mavarData(1, 19) = "": mavarData(2, 19) = "ระบบสตาร์ท"
    mavarData(1, 20) = "": mavarData(2, 20) = "ระบบแสงสว่าง , ไฟสัญญาณ"
    mavarData(1, 21) = "": mavarData(2, 21) = "แบตเตอรี่,ข้อต่อสายไฟ"

    mavarData(1, 22) = "040": mavarData(2, 22) = "ระบบเชื้อเพลิง"
    mavarData(1, 23) = "": mavarData(2, 23) = "ปั๊มน้ำมัน,คาร์บิวเรเตอร์"
    mavarData(1, 24) = "": mavarData(2, 24) = "ปั๊มหัวฉีด,หัวฉีด"
    mavarData(1, 25) = "": mavarData(2, 25) = "ถังน้ำมัน,ท่อ"

    mavarData(1, 26) = "050": mavarData(2, 26) = "ระบบบังคับเลี้ยว"
    mavarData(1, 27) = "": mavarData(2, 27) = "กระปุกพวงมาลัย"
    mavarData(1, 28) = "": mavarData(2, 28) = "คันชัก-คันโยก,ลูกหมาก"
    mavarData(1, 29) = "": mavarData(2, 29) = "ปั๊ม,กระบอก,สายไฮดรอลิค"
    mavarData(1, 30) = "": mavarData(2, 30) = "ระยะฟรี"

    mavarData(1, 31) = "060": mavarData(2, 31) = "ระบบห้ามล้อ"
    mavarData(1, 32) = "": mavarData(2, 32) = "แม่ปั๊ม,ลูกปั๊ม"
    mavarData(1, 33) = "": mavarData(2, 33) = "หม้อลมเบรค,ขับล้อ"
    mavarData(1, 34) = "": mavarData(2, 34) = "เบรค,ผ้าเบรค"
    mavarData(1, 35) = "": mavarData(2, 35) = "เบรคมือ"
    mavarData(1, 36) = "": mavarData(2, 36) = "ระยะฟรีเบรค"

    mavarData(1, 37) = "070": mavarData(2, 37) = "ระบบตัวถังและกระบะ"
    mavarData(1, 38) = "": mavarData(2, 38) = "ตัวถังภายนอกและภายใน"
    mavarData(1, 39) = "": mavarData(2, 39) = "คันบังคับ"
    mavarData(1, 40) = "": mavarData(2, 40) = "เบาะนั่ง"
    mavarData(1, 41) = "": mavarData(2, 41) = "หน้าปัทม์ต่างๆ"

    mavarData(1, 42) = "080": mavarData(2, 42) = "ระบบไฮดรอลิค"
    mavarData(1, 43) = "": mavarData(2, 43) = "ปั๊ม/มอเตอร์"
    mavarData(1, 44) = "": mavarData(2, 44) = "วาล์ว/เกจ์"
    mavarData(1, 45) = "": mavarData(2, 45) = "ถังน้ำมัน,ท่อต่อ"
    mavarData(1, 46) = "": mavarData(2, 46) = "คันบังคับ"

    mavarData(1, 47) = "090": mavarData(2, 47) = "ระบบอุปกรณ์ที่ติดพื้นดิน"
    mavarData(1, 48) = "": mavarData(2, 48) = "ล้อยาง/ตีนระขาบ"
    mavarData(1, 49) = "": mavarData(2, 49) = "กระทะล้อ/ลูกรอก"
    mavarData(1, 50) = "": mavarData(2, 50) = "เพลาขับล้อ"

    mavarData(1, 51) = "110": mavarData(2, 51) = "อุปกรณ์ที่ติดเครื่องจักร"
    mavarData(1, 52) = "": mavarData(2, 52) = "ใบมีด/ปุ๋งกี๋/ริปเปอร์"
    mavarData(1, 53) = "": mavarData(2, 53) = "ปั๊มจั่นยก/วินซ์"
    mavarData(1, 54) = "": mavarData(2, 54) = "เครื่องยนต์สำหรับอุปกรณ์"
    mavarData(1, 55) = "": mavarData(2, 55) = "เครื่องอัดลม"
    mavarData(1, 56) = "": mavarData(2, 56) = "อุปกรณ์หล่อลื่น"
    mavarData(1, 57) = "": mavarData(2, 57) = "อุปกรณ์อื่นๆติดเครื่องจักรฯ"

    mavarData(1, 58) = "130": mavarData(2, 58) = "เบ็ตเตล็ด"
    mavarData(1, 59) = "": mavarData(2, 59) = "ชุดลากต่อพวง"
    mavarData(1, 60) = "": mavarData(2, 60) = "อุปกรณ์พ่นสี"
    mavarData(1, 61) = "": mavarData(2, 61) = "อุปกรณ์วิทยุรับ-ส่ง"
    mavarData(1, 62) = "": mavarData(2, 62) = "อุปกรณ์เบ็ดเตล็ด ฯลฯ"
    
    GridEX1.ItemCount = mRowCount
End Sub

Private Sub cmdAdd_Click()
'   Call SetButton(Add, frmEMSS901_R)
End Sub

Private Sub cmdCancel_Click()
'   Call SetButton(Initial, frmEMSS901_R)
End Sub

Private Sub cmdEdit_Click()
'   Call SetButton(Edit, frmEMSS901_R)
End Sub

Private Sub cmdExit_Click()
  Unload Me
End Sub

