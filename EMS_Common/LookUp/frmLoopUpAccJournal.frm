VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS204 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการลงบัญชี [ACCS204]"
   ClientHeight    =   5430
   ClientLeft      =   105
   ClientTop       =   780
   ClientWidth     =   10425
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5430
   ScaleWidth      =   10425
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5400
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   10400
      Begin EMS.SmartTextBox txtDetail 
         Height          =   735
         Left            =   1920
         TabIndex        =   5
         Top             =   4000
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "(แจ้งหนี้ค่าเช่า ประจำเดือน มี.ค 53 ของงานบำรุง รหัสงาน W แจ้งหนี้ไปยังผู้เช่า 755-00 [ศุนย์สร้างและบูรณะสะพานที่ 3 (ปทุมธานี)])"
         Alignment       =   0
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   120
         TabIndex        =   3
         Top             =   4900
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   8905
         TabIndex        =   2
         Top             =   4900
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   120
         TabIndex        =   0
         Top             =   120
         Width           =   10120
         _ExtentX        =   17859
         _ExtentY        =   6588
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS204.frx":0000
         FormatStyle(2)  =   "frmACCS204.frx":00E0
         FormatStyle(3)  =   "frmACCS204.frx":023C
         FormatStyle(4)  =   "frmACCS204.frx":02EC
         FormatStyle(5)  =   "frmACCS204.frx":03A0
         FormatStyle(6)  =   "frmACCS204.frx":0478
         FormatStyle(7)  =   "frmACCS204.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS204.frx":0550
      End
      Begin VB.Label lblDetail 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการลงบัญชี"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   4020
         Width           =   1590
      End
   End
End
Attribute VB_Name = "frmACCS204"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS204"
Private Const SCREEN_ID = "ACCS204"
Private Const TITLE_NAME = "ข้อมูลการลงบัญชี"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean

Private frmType As Integer

Private m_OPTION_STATUS As Boolean
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

'================================= Sub Program ==================================

Public Sub SetForm(Index As Integer)
   frmType = Index
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub AddData()
    Dim Data(6) As String
    Select Case frmType
        Case 0
            Dim Data_ACCS205(6) As String

            Data_ACCS205(0) = "03/08/2553"
            Data_ACCS205(1) = "EF18-240-53-000020"
            Data_ACCS205(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data_ACCS205(3) = "260/2"
            Data_ACCS205(4) = "1,958.00"
            Data_ACCS205(5) = ""
            mCArray.Add (Data_ACCS205)
            
            Data_ACCS205(0) = ""
            Data_ACCS205(1) = ""
            Data_ACCS205(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data_ACCS205(3) = "301/2"
            Data_ACCS205(4) = ""
            Data_ACCS205(5) = "1,958.00"
            mCArray.Add (Data_ACCS205)
        
            Data_ACCS205(0) = ""
            Data_ACCS205(1) = ""
            Data_ACCS205(2) = "(เพิ่มหนี้ค่าเช่าประจำเดือน ก.ค. 53 ของ 719-00 [ศุนย์สร้างและบูรณะสะพานที่ 2 (ขอนแก่น)] รหัส W,V เลขที่เอกสาร DN240-53-001230 ,อ้างอิงใบแจ้งหนี้เลขที่ INV240-53-000107 )"
            Data_ACCS205(3) = ""
            Data_ACCS205(4) = ""
            Data_ACCS205(5) = ""
            mCArray.Add (Data_ACCS205)
              
            Data_ACCS205(0) = "03/08/2553"
            Data_ACCS205(1) = "EF18-240-53-000021"
            Data_ACCS205(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data_ACCS205(3) = "260/2"
            Data_ACCS205(4) = "4,750.00"
            Data_ACCS205(5) = ""
            mCArray.Add (Data_ACCS205)
              
            Data_ACCS205(0) = ""
            Data_ACCS205(1) = ""
            Data_ACCS205(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data_ACCS205(3) = "301/2"
            Data_ACCS205(4) = ""
            Data_ACCS205(5) = "4,750.00"
            mCArray.Add (Data_ACCS205)
        
            Data_ACCS205(0) = ""
            Data_ACCS205(1) = ""
            Data_ACCS205(2) = "(เพิ่มหนี้ค่าเช่าประจำเดือน ก.ค. 53 ของ 755-00 [ศุนย์สร้างและบูรณะสะพานที่ 3 (ปทุมธานี)] รหัส W เลขที่เอกสาร DN240-53-002242 ,อ้างอิงใบแจ้งหนี้เลขที่ INV240-53-000109 )"
            Data_ACCS205(3) = ""
            Data_ACCS205(4) = ""
            Data_ACCS205(5) = ""
            mCArray.Add (Data_ACCS205)
              
            Data_ACCS205(0) = "03/08/2553"
            Data_ACCS205(1) = "EF18-240-53-000022"
            Data_ACCS205(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data_ACCS205(3) = "260/2"
            Data_ACCS205(4) = "12,750.00"
            Data_ACCS205(5) = ""
            mCArray.Add (Data_ACCS205)
        
            Data_ACCS205(0) = ""
            Data_ACCS205(1) = ""
            Data_ACCS205(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data_ACCS205(3) = "301/2"
            Data_ACCS205(4) = ""
            Data_ACCS205(5) = "12,750.00"
            mCArray.Add (Data_ACCS205)
        
            Data_ACCS205(0) = ""
            Data_ACCS205(1) = ""
            Data_ACCS205(2) = "(ลดหนี้ค่าเช่าประจำเดือน ก.ค. 53 ของ 755-00 [ศุนย์สร้างและบูรณะสะพานที่ 3 (ปทุมธานี)] รหัส O เลขที่เอกสาร CN240-53-000055 ,อ้างอิงใบแจ้งหนี้เลขที่ INV240-53-000078 )"
            Data_ACCS205(3) = ""
            Data_ACCS205(4) = ""
            Data_ACCS205(5) = ""
            mCArray.Add (Data_ACCS205)
        
            txtDetail.Text = "(เพิ่มหนี้ค่าเช่าประจำเดือน ก.ค. 53 ของ 719-00 [ศุนย์สร้างและบูรณะสะพานที่ 2 (ขอนแก่น)] รหัส W,V เลขที่เอกสาร DN240-53-001230 ,อ้างอิงใบแจ้งหนี้เลขที่ INV240-53-000107 )"
          
        Case 1
            Data(0) = "23/08/2553"
            Data(1) = "EF18-240-53-000020"
            Data(2) = "Dr. "
            Data(3) = ""
            Data(4) = "2,940.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้อื่นๆ "
            Data(3) = "320/4"
            Data(4) = ""
            Data(5) = "2,940.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "ยึดเงินประกันสัญญาของ ห้างหุ้นส่วนจำกัด  ส.พาณิชย์จักรกล ตามประกาศขายทอดตลาดเลขที่ สพ.2/1/2553 "
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            txtDetail.Text = "ยึดเงินประกันสัญญาของ ห้างหุ้นส่วนจำกัด  ส.พาณิชย์จักรกล ตามประกาศขายทอดตลาดเลขที่ สพ.2/1/2553 "
            
        Case 2
            Data(0) = "23/08/2553"
            Data(1) = "EF18-240-53-000330"
            Data(2) = "Dr. "
            Data(3) = ""
            Data(4) = "3,256.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้อื่นๆ "
            Data(3) = "320/4"
            Data(4) = ""
            Data(5) = "3,256.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "ยึดเงินประกันตัวลูกจ้างของนายนายทางเสมอ ไชยยศ เนื่องจากทำผิดข้อตกลงในการทำงาน"
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            txtDetail.Text = "ยึดเงินประกันตัวลูกจ้างของนายนายทางเสมอ ไชยยศ เนื่องจากทำผิดข้อตกลงในการทำงาน"
            
        Case 3
            Data(0) = "02/08/2553"
            Data(1) = "EF18-240-53-000001"
            Data(2) = "Dr. ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data(3) = "260/1"
            Data(4) = "295,078.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง) "
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "295,078.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "แจ้งหนี้ค่าเช่าประจำเดือน ก.ค.53  ของ 311-00 แขวางการทางสงขลาที่ 1 รหัสอ้างอิงใบแจ้งหนี้ เลขที่ JNV311-53-000001"
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            txtDetail.Text = "แจ้งหนี้ค่าเช่าประจำเดือน ก.ค.53  ของ 311-00 แขวางการทางสงขลาที่ 1 รหัสอ้างอิงใบแจ้งหนี้ เลขที่ JNV311-53-000001"
            
        Case 4
            Data(0) = "13/05/2553"
            Data(1) = "EF18-240-53-000445"
            Data(2) = "Dr. เงินฝากกระทรวงการคลัง"
            Data(3) = "295"
            Data(4) = "1,202.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "1,202.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = " รับเงินรายได้ค่าเช่าที่นำส่งเข้าบัญชเงินฝากกระทรวงการคลัง จาก 411-00 แขวงการทางกรุงเทพ ตามเอกสารแจ้งหนี้เลขที่ INV411-53-000145 "
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            txtDetail.Text = " รับเงินรายได้ค่าเช่าที่นำส่งเข้าบัญชเงินฝากกระทรวงการคลัง จาก 411-00 แขวงการทางกรุงเทพ ตามเอกสารแจ้งหนี้เลขที่ INV411-53-000145 "
        
        Case 5
            Data(0) = "06/08/2553"
            Data(1) = "EF18-755-53-000243"
            Data(2) = "Dr. เงินสด"
            Data(3) = "252"
            Data(4) = "292,918.00 "
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. ลูกหนี้ค่าเช่า (งานก่อสร้าง)"
            Data(3) = "260/2"
            Data(4) = ""
            Data(5) = "292,918.00 "
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = " รับเงินรายได้ค่าเช่าเครื่องจักรกล จาก 755-00 ศูนย์สร้างและบูรณสะพานที่ 3 (ปทุมธานี) ตามเอกสารแจ้งหนี้เลขที่ INV411-53-000145 "
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            txtDetail.Text = "รับเงินรายได้ค่าเช่าเครื่องจักรกล จาก 755-00 ศูนย์สร้างและบูรณสะพานที่ 3 (ปทุมธานี) ตามเอกสารแจ้งหนี้เลขที่ INV411-53-000145 "
        
        Case 6
            Data(0) = "14/05/2553"
            Data(1) = "EF18-319-53-000774"
            Data(2) = "Dr. ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data(3) = "260/1"
            Data(4) = "254,460.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "254,460.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = " แจ้งหนี้ค่าเช่าไปยังผู้เช่า 319-00 สำนักงานบำรุงทางสงขลาที่ 2 เอกสารแจ้งหนี้เลขที่ INV319-53-000001 "
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            txtDetail.Text = " แจ้งหนี้ค่าเช่าไปยังผู้เช่า 319-00 สำนักงานบำรุงทางสงขลาที่ 2 เอกสารแจ้งหนี้เลขที่ INV319-53-000001 "
        Case 7
            Data(0) = "14/09/2553"
            Data(1) = "EF18-240-53-000013"
            Data(2) = "Dr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = "2,410.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้รอถอนคืน"
            Data(3) = "158"
            Data(4) = ""
            Data(5) = "2,410.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = " (บันทึกยืนยันรายได้รอถอนคืนของ 411-00 แขวงการทางกรุงเทพ อ้างอิงเอกสารเลขที่ INV411-53-000001) "
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            txtDetail.Text = " (บันทึกยืนยันรายได้รอถอนคืนของ 411-00 แขวงการทางกรุงเทพ อ้างอิงเอกสารเลขที่ INV411-53-000001) "
        Case Else
            Data(0) = "05/08/2553"
            Data(1) = "EF18-557-53-000001"
            Data(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data(3) = "260/1"
            Data(4) = "292,918.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "292,918.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "(แจ้งหนี้ค่าเช่าไปยังผู้เช่า 557-00 [แขวงการทางอุตรดิตถ์ที่ 1] ประจำเดือน มี.ค 53 รหัสงาน W อ้างอิงใบแจ้งหนี้เลขที่ INV557-53-0001 )"
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = "05/08/2553"
            Data(1) = "EF18-558-53-000031"
            Data(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data(3) = "260/1"
            Data(4) = "45,680.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "45,680.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "(แจ้งหนี้ค่าเช่าไปยังผู้เช่า 558-00 [แขวงการทางอุตรดิตถ์ที่ 2] ประจำเดือน มี.ค 53 รหัสงาน C อ้างอิงใบแจ้งหนี้เลขที่ INV558-53-0002 )"
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = "05/08/2553"
            Data(1) = "EF18-558-53-000011"
            Data(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data(3) = "260/1"
            Data(4) = "45,680.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "45,680.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "(แจ้งหนี้ค่าเช่าไปยังผู้เช่า 558-00 [แขวงการทางอุตรดิตถ์ที่ 2] ประจำเดือน มี.ค 53 รหัสงาน O อ้างอิงใบแจ้งหนี้เลขที่ INV558-53-0003 )"
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = "05/08/2553"
            Data(1) = "EF18-719-53-000021"
            Data(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data(3) = "260/1"
            Data(4) = "1,181,372.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "1,181,372.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "(แจ้งหนี้ค่าเช่าไปยังผู้เช่า 719-00 [ศุนย์สร้างและบูรณะสะพานที่ 2 (ขอนแก่น)] ประจำเดือน มี.ค 53 รหัสงาน W,V,S อ้างอิงใบแจ้งหนี้เลขที่ INV719-53-0014 )"
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = "05/08/2553"
            Data(1) = "EF18-755-53-000412"
             Data(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data(3) = "260/1"
            Data(4) = "292,918.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "292,918.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "(แจ้งหนี้ค่าเช่าไปยังผู้เช่า 755-00 [ศุนย์สร้างและบูรณะสะพานที่ 3 (ปทุมธานี)] ประจำเดือน มี.ค 53 รหัสงาน W อ้างอิงใบแจ้งหนี้เลขที่ INV755-53-0001 )"
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = "05/08/2553"
            Data(1) = "EF18-755-53-000413"
            Data(2) = "Dr.  ลูกหนี้ค่าเช่า (งานบำรุง)"
            Data(3) = "260/1"
            Data(4) = "145,012.00"
            Data(5) = ""
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "     Cr. รายได้ค่าเช่า (งานบำรุง)"
            Data(3) = "301/1"
            Data(4) = ""
            Data(5) = "145,012.00"
            mCArray.Add (Data)
            
            Data(0) = ""
            Data(1) = ""
            Data(2) = "(แจ้งหนี้ค่าเช่าไปยังผู้เช่า 755-00 [ศุนย์สร้างและบูรณะสะพานที่ 3 (ปทุมธานี)] ประจำเดือน มี.ค 53 รหัสงาน O อ้างอิงใบแจ้งหนี้เลขที่ INV755-53-0002 )"
            Data(3) = ""
            Data(4) = ""
            Data(5) = ""
            mCArray.Add (Data)
    End Select
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)


      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงการลงบัญชี", 4, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต", 3, jgexAlignRight)
   
      m_TotalWidth = 18
      Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
   
      grdData.Columns(1).Width = 1095
      grdData.Columns(2).Width = 1740
      grdData.Columns(3).Width = 3000
      grdData.Columns(4).Width = 1062
      grdData.Columns(5).Width = 1440
      grdData.Columns(6).Width = 1455

   
      Call mCArray.Init(6)
      Call AddData
      
      Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   bFromLoad = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================= Button =================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
