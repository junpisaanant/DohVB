VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS834 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
   ClientHeight    =   7095
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   3
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   45
         TabIndex        =   11
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   8730
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   7290
         TabIndex        =   8
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   7
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   6
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   5
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   4
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   45
      TabIndex        =   0
      Top             =   -45
      Width           =   11550
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   45
         TabIndex        =   25
         Top             =   6255
         Width           =   11310
         Begin EMS.SmartTextBox SmartTextBox11 
            Height          =   315
            Left            =   3960
            TabIndex        =   26
            Top             =   0
            Width           =   1635
            _extentx        =   2884
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "31/12/2546"
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":0000
         End
         Begin EMS.SmartTextBox SmartTextBox12 
            Height          =   315
            Left            =   9675
            TabIndex        =   27
            Top             =   0
            Width           =   1635
            _extentx        =   2884
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "31/12/2546"
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":002C
         End
         Begin EMS.SmartTextBox SmartTextBox14 
            Height          =   315
            Left            =   1080
            TabIndex        =   28
            Top             =   0
            Width           =   1635
            _extentx        =   2884
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "User ID."
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":0058
         End
         Begin EMS.SmartTextBox SmartTextBox15 
            Height          =   315
            Left            =   6705
            TabIndex        =   29
            Top             =   0
            Width           =   1635
            _extentx        =   2884
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "User ID."
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":0084
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8280
            TabIndex        =   33
            Top             =   45
            Width           =   1365
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5625
            TabIndex        =   32
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้บับทึก : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   0
            TabIndex        =   31
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึก : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2790
            TabIndex        =   30
            Top             =   45
            Width           =   1140
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกเงื่อนไข"
         Height          =   1560
         Left            =   180
         TabIndex        =   12
         Top             =   135
         Width           =   11220
         Begin VB.OptionButton Option1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "งานเงินทุนหมุนเวียน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF8800&
            Height          =   420
            Left            =   3330
            TabIndex        =   41
            Top             =   135
            Value           =   -1  'True
            Width           =   2715
         End
         Begin VB.OptionButton Option2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นอกเงินทุนหมุนเวียน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF8800&
            Height          =   420
            Left            =   6570
            TabIndex        =   40
            Top             =   135
            Width           =   2715
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   375
            Index           =   4
            Left            =   7860
            TabIndex        =   36
            Top             =   1035
            Width           =   375
         End
         Begin VB.ComboBox Combo2 
            Height          =   315
            ItemData        =   "frmEMSS834.frx":00B0
            Left            =   7215
            List            =   "frmEMSS834.frx":00BD
            TabIndex        =   34
            Top             =   720
            Width           =   2600
         End
         Begin VB.CommandButton Command3 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10050
            TabIndex        =   24
            Top             =   135
            Width           =   1095
         End
         Begin VB.CommandButton Command2 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10050
            TabIndex        =   23
            Top             =   615
            Width           =   1095
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   375
            Index           =   3
            Left            =   2655
            TabIndex        =   17
            Top             =   1035
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   375
            Index           =   2
            Left            =   2655
            TabIndex        =   13
            Top             =   675
            Width           =   375
         End
         Begin EMS.SmartTextBox SmartTextBox13 
            Height          =   315
            Left            =   1995
            TabIndex        =   14
            Top             =   720
            Width           =   645
            _extentx        =   1138
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":0130
         End
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   3060
            TabIndex        =   16
            Top             =   720
            Width           =   2595
            _extentx        =   4577
            _extenty        =   556
            alignment       =   2
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":015C
         End
         Begin EMS.SmartTextBox SmartTextBox3 
            Height          =   315
            Left            =   1995
            TabIndex        =   18
            Top             =   1080
            Width           =   645
            _extentx        =   1138
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":0188
         End
         Begin EMS.SmartTextBox SmartTextBox4 
            Height          =   315
            Left            =   3060
            TabIndex        =   20
            Top             =   1080
            Width           =   2595
            _extentx        =   4577
            _extenty        =   556
            alignment       =   2
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":01B4
         End
         Begin EMS.SmartTextBox SmartTextBox2 
            Height          =   315
            Left            =   1995
            TabIndex        =   21
            Top             =   360
            Width           =   645
            _extentx        =   1138
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":01E0
         End
         Begin EMS.SmartTextBox SmartTextBox6 
            Height          =   315
            Left            =   7200
            TabIndex        =   37
            Top             =   1080
            Width           =   645
            _extentx        =   1138
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":020C
         End
         Begin EMS.SmartTextBox SmartTextBox7 
            Height          =   315
            Left            =   8265
            TabIndex        =   38
            Top             =   1080
            Width           =   2595
            _extentx        =   4577
            _extenty        =   556
            alignment       =   2
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS834.frx":0238
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5625
            TabIndex        =   39
            Top             =   1125
            Width           =   1545
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการอนุมัติ  :  "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Index           =   3
            Left            =   4830
            TabIndex        =   35
            Top             =   765
            Width           =   2400
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ : "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   0
            Left            =   285
            TabIndex        =   22
            Top             =   405
            Width           =   1635
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักร จาก : "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   375
            TabIndex        =   19
            Top             =   1125
            Width           =   1545
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล : "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   525
            TabIndex        =   15
            Top             =   765
            Width           =   1395
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5190
         Left            =   135
         TabIndex        =   1
         Top             =   1395
         Width           =   11310
         Begin GridEX20.GridEX GridEX1 
            Height          =   4245
            Left            =   180
            TabIndex        =   2
            Top             =   450
            Width           =   10950
            _ExtentX        =   19315
            _ExtentY        =   7488
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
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
            FormatStyle(1)  =   "frmEMSS834.frx":0264
            FormatStyle(2)  =   "frmEMSS834.frx":03C0
            FormatStyle(3)  =   "frmEMSS834.frx":0470
            FormatStyle(4)  =   "frmEMSS834.frx":0524
            FormatStyle(5)  =   "frmEMSS834.frx":05FC
            FormatStyle(6)  =   "frmEMSS834.frx":06B4
            ImageCount      =   0
            PrinterProperties=   "frmEMSS834.frx":0794
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00E0E0E0&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   4455
            Left            =   45
            Top             =   330
            Width           =   11220
         End
      End
   End
End
Attribute VB_Name = "frmEMSS834"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS834"
Private Const SCREEN_ID = "EMSS834"
Private Const TITLE_NAME = "สืบค้นข้อมูลตรวจสอบสภาพเครื่องจักร(จน.2)"

Dim mavarData() As Variant
Dim mRowCount As Long


Private Sub cmdAdd_Click()
   Call bSetUI(Add)
   
End Sub

Private Sub cmdCancel_Click()
   Call bSetUI(Initial)
End Sub

Private Sub cmdEdit_Click()
   Call bSetUI(Edit)
End Sub

Private Sub cmdExit_Click()
    Unload frmEMSS834
    Set frmEMSS834 = Nothing
End Sub

Private Sub cmdFind_Click(Index As Integer)
   If Index = 1 Then
   ElseIf Index = 2 Then
      frmEMSS815.show 1 'หาหน่วยงาน
   ElseIf Index = 3 Then
      frmEMSS814.show 1 'หารหัสประเภทเครื่องจักร
   ElseIf Index = 4 Then
      frmEMSS814.show 1 'หารหัสประเภทเครื่องจักร
   End If
End Sub

Private Sub cmdSave_Click()
   Call bSetUI(Initial)
End Sub

Private Sub Command5_Click()
   Unload Me
End Sub

Private Sub Form_Activate()
    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    
    'lblIn_Out.Caption = frmMainMenu.pIn_Out
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmEMSS834 = Nothing
End Sub

Private Sub Form_Load()
   
   Call InitialGrid
   Call bSetUI(Initial)
   Shape1.FillColor = COLOR_TAB_PANEL
End Sub
Private Sub InitialGrid()
Dim i As Long
Dim j As Long
Dim nRows As Long

'GridEX1.เครื่องตัดหญ้าแบบสะพาย
Dim colNew As JSColumn

'col1
   Set colNew = GridEX1.Columns.Add("หน่วยงาน", jgexText, , "")
   colNew.Width = 2000
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignLeft
   
'col2
   Set colNew = GridEX1.Columns.Add("หมายเลขเครื่องจักร", jgexText, , "") 'หมายเลขเครื่องจักร
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
  'col3
   Set colNew = GridEX1.Columns.Add("ชื่อเครื่องจักรฯ", jgexText, , "ชื่อเครื่องจักรฯ")
   colNew.Width = 2800
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignLeft

   Set colNew = GridEX1.Columns.Add("หมายเลขตัวรถ", jgexText, , "หมายเลขตัวรถ")
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("หมายเลขเครื่องยนต์", jgexText, , "หมายเลขเครื่องยนต์")
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("ดัชนีสภาพ", jgexText, , "")
   colNew.Width = 1000
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("ประเมินค่าซ่อม", jgexText, , "")
   colNew.Width = 1200
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignRight

   Set colNew = GridEX1.Columns.Add("สามารถปฏิบัติงานได้", jgexText, , "")
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("มูลค่า(วิธีของกระทรวงการคลัง)", jgexText, , "")
   colNew.Width = 2000
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignRight
   
   Set colNew = GridEX1.Columns.Add("มูลค่า(ประเมินตามสภาพจริง)", jgexText, , "")
   colNew.Width = 2000
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignRight
   
   Set colNew = GridEX1.Columns.Add("มูลค่า(วิธีของสำนักงบฯ)", jgexText, , "")
   colNew.Width = 2000
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignRight
   
   Set colNew = GridEX1.Columns.Add("ความเห็นคณะกรรมการ", jgexText, , "")
   colNew.Width = 2500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignLeft
   
   Set colNew = GridEX1.Columns.Add("เลขที่ จน.2", jgexText, , "") 'เลขที่ จน.2
   colNew.Width = 1000
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   
    mRowCount = 20
    ReDim mavarData(1 To 10, 1 To mRowCount)
    'Filling the dataset
   'mavarData(1, 1) = "1": mavarData(2, 1) = "04 - 2368 97 - 7": mavarData(3, 1) = " เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 1) = "529": mavarData(5, 1) = "ว่าง": mavarData(6, 1) = "OLEO-MAC / 740T": mavarData(7, 1) = "LN5600988358": mavarData(8, 1) = "": mavarData(8, 1) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 1) = "31/12/2546"
'   mavarData(1, 2) = "2": mavarData(2, 2) = "04 - 2392 97 - 2": mavarData(3, 2) = " เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 2) = "OLEO-MAC / 740T": mavarData(5, 2) = "LN5600988358": mavarData(6, 2) = "1586413241": mavarData(7, 2) = "": mavarData(8, 2) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 2) = "31/12/2546"
'   mavarData(1, 3) = "3": mavarData(2, 3) = "04 - 2399 97 - 8": mavarData(3, 3) = " เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 3) = "OLEO-MAC / 740T": mavarData(5, 3) = "LN5600988358": mavarData(6, 3) = "1586413252": mavarData(7, 3) = "": mavarData(8, 3) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 3) = "31/12/2546"
'   mavarData(1, 4) = "4": mavarData(2, 4) = "05 - 2368 97 - 7": mavarData(3, 4) = " เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 4) = "OLEO-MAC / 740T": mavarData(5, 4) = "LN5600988358": mavarData(6, 4) = "1586413238": mavarData(7, 4) = "": mavarData(8, 4) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 4) = "31/12/2546"
   GridEX1.ItemCount = mRowCount
End Sub

'Private Sub GridEX1_DropList(ByVal ColIndex As Integer)
'Dim lValue As JSValueList
'   If ColIndex = 7 Then
'      Set lValue = GridEX1.Columns(7).ValueList
'      lValue.Clear
'      lValue.Add "1", "ควรจำหน่าย"
'      lValue.Add "2", "ควรระงับ"
'      lValue.Add "3", ""
'   End If
'
'End Sub

Private Sub GridEX1_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
   
   Values(1) = mavarData(1, RowIndex)
   Values(2) = mavarData(2, RowIndex)
   Values(3) = mavarData(3, RowIndex)
   Values(4) = mavarData(4, RowIndex)
   Values(5) = mavarData(5, RowIndex)
   Values(6) = mavarData(6, RowIndex)
   Values(7) = mavarData(7, RowIndex)
'   Values(8) = mavarData(8, RowIndex)
'   Values(9) = mavarData(9, RowIndex)
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
'         cmdAdd.Enabled = True
'         cmdEdit.Enabled = True
'         cmdAdd.Visible = True
'         cmdEdit.Visible = True
'         cmdDelete.Visible = True
'         cmdSearch.Visible = True
'         cmdPrint.Visible = True
'         cmdSave.Visible = False
'         cmdCancel.Visible = False
'         cmdExit.Visible = True
         
         
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
          cmdSave.Visible = False
          cmdCancel.Visible = False
         cmdPrint.Visible = True
         cmdExit.Visible = True
      Case Enum_ScrMode.Add
         cmdAdd.enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
      Case Enum_ScrMode.Edit
         cmdAdd.Visible = False
         cmdEdit.enabled = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

