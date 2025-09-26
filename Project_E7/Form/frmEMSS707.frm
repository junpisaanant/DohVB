VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS707 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7410
   ClientLeft      =   -525
   ClientTop       =   1305
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7410
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4680
      TabIndex        =   16
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdAssign 
      Caption         =   "กำหนดสภาพดี"
      Height          =   300
      Left            =   7980
      TabIndex        =   17
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10470
      TabIndex        =   20
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "สรุป"
      Height          =   300
      Left            =   120
      TabIndex        =   12
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdExcept 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   1260
      TabIndex        =   13
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9330
      TabIndex        =   18
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3525
      TabIndex        =   15
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   45
      TabIndex        =   21
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   9180
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   330
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   11115
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   330
         Width           =   315
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   345
         Left            =   60
         TabIndex        =   30
         Top             =   6240
         Width           =   11385
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS707.frx":0000
            textfont        =   "frmEMSS707.frx":002C
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3420
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS707.frx":0058
            textfont        =   "frmEMSS707.frx":0084
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6300
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS707.frx":00B0
            textfont        =   "frmEMSS707.frx":00DC
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9360
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   0
            Width           =   2025
            _extentx        =   3572
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS707.frx":0108
            textfont        =   "frmEMSS707.frx":0134
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   180
            TabIndex        =   38
            Top             =   45
            Width           =   555
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2760
            TabIndex        =   37
            Top             =   45
            Width           =   855
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8400
            TabIndex        =   36
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5580
            TabIndex        =   35
            Top             =   45
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2190
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   322
         Width           =   315
      End
      Begin EMS.SmartTextBox txtBGYear 
         Height          =   315
         Left            =   1410
         TabIndex        =   0
         Top             =   315
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS707.frx":0160
         textfont        =   "frmEMSS707.frx":018C
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2190
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   675
         Width           =   4875
         _extentx        =   8599
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS707.frx":01B8
         textfont        =   "frmEMSS707.frx":01E4
      End
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1410
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   675
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS707.frx":0210
         textfont        =   "frmEMSS707.frx":023C
      End
      Begin EMS.SmartTextBox txtDocDate 
         Height          =   315
         Left            =   3930
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   315
         Width           =   1455
         _extentx        =   2566
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS707.frx":0268
         textfont        =   "frmEMSS707.frx":0294
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4005
         Left            =   120
         TabIndex        =   5
         Top             =   1110
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   7064
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp7        =   0
         ColumnsCount    =   9
         Column(1)       =   "frmEMSS707.frx":02C0
         Column(2)       =   "frmEMSS707.frx":0428
         Column(3)       =   "frmEMSS707.frx":0580
         Column(4)       =   "frmEMSS707.frx":06AC
         Column(5)       =   "frmEMSS707.frx":0800
         Column(6)       =   "frmEMSS707.frx":0970
         Column(7)       =   "frmEMSS707.frx":0A90
         Column(8)       =   "frmEMSS707.frx":0BB8
         Column(9)       =   "frmEMSS707.frx":0CE0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS707.frx":0E14
         FormatStyle(2)  =   "frmEMSS707.frx":0F70
         FormatStyle(3)  =   "frmEMSS707.frx":1020
         FormatStyle(4)  =   "frmEMSS707.frx":10D4
         FormatStyle(5)  =   "frmEMSS707.frx":11AC
         FormatStyle(6)  =   "frmEMSS707.frx":1264
         ImageCount      =   0
         PrinterProperties=   "frmEMSS707.frx":1344
      End
      Begin EMS.SmartTextBox txtCommittee1Pos 
         Height          =   315
         Left            =   1605
         TabIndex        =   7
         Top             =   5685
         Width           =   2505
         _extentx        =   4419
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   100
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS707.frx":151C
         textfont        =   "frmEMSS707.frx":1548
      End
      Begin EMS.ComboSelect cboCommittee1Name 
         Height          =   315
         Left            =   1605
         TabIndex        =   6
         Top             =   5340
         Width           =   2505
         _extentx        =   4419
         _extenty        =   556
         font            =   "frmEMSS707.frx":1574
      End
      Begin EMS.SmartTextBox txtCommittee2Pos 
         Height          =   315
         Left            =   5265
         TabIndex        =   9
         Top             =   5685
         Width           =   2505
         _extentx        =   4419
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   100
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS707.frx":15A0
         textfont        =   "frmEMSS707.frx":15CC
      End
      Begin EMS.ComboSelect cboCommittee2Name 
         Height          =   315
         Left            =   5265
         TabIndex        =   8
         Top             =   5340
         Width           =   2505
         _extentx        =   4419
         _extenty        =   556
         font            =   "frmEMSS707.frx":15F8
      End
      Begin EMS.SmartTextBox txtCommittee3Pos 
         Height          =   315
         Left            =   8895
         TabIndex        =   11
         Top             =   5685
         Width           =   2505
         _extentx        =   4419
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   100
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS707.frx":1624
         textfont        =   "frmEMSS707.frx":1650
      End
      Begin EMS.ComboSelect cboCommittee3Name 
         Height          =   315
         Left            =   8895
         TabIndex        =   10
         Top             =   5340
         Width           =   2505
         _extentx        =   4419
         _extenty        =   556
         font            =   "frmEMSS707.frx":167C
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   8085
         TabIndex        =   1
         Top             =   330
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   10020
         TabIndex        =   3
         Top             =   330
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblAuditDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9735
         TabIndex        =   46
         Top             =   330
         Width           =   180
      End
      Begin VB.Label lblAuditDateFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เริ่มทำการตรวจสอบวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6285
         TabIndex        =   45
         Top             =   330
         Width           =   1695
      End
      Begin VB.Label lblComittee1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประธานกรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   270
         TabIndex        =   44
         Top             =   5400
         Width           =   1215
      End
      Begin VB.Label lblComittee1Pos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   885
         TabIndex        =   43
         Top             =   5685
         Width           =   600
      End
      Begin VB.Label lblCommittee2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4485
         TabIndex        =   42
         Top             =   5400
         Width           =   660
      End
      Begin VB.Label lblCommittee2Pos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4545
         TabIndex        =   41
         Top             =   5685
         Width           =   600
      End
      Begin VB.Label lblCommittee3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8115
         TabIndex        =   40
         Top             =   5400
         Width           =   660
      End
      Begin VB.Label lblCommittee3Pos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8175
         TabIndex        =   39
         Top             =   5685
         Width           =   600
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2910
         TabIndex        =   29
         Top             =   315
         Width           =   975
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   105
         TabIndex        =   24
         Top             =   675
         Width           =   1260
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   390
         TabIndex        =   22
         Top             =   315
         Width           =   975
      End
   End
   Begin EMS.SmartTextBox SmartTextBox3 
      Height          =   315
      Left            =   2580
      TabIndex        =   26
      Top             =   5220
      Width           =   735
      _extentx        =   1296
      _extenty        =   556
      borderstyle     =   0
      bordercolor     =   0
      disableforecolor=   0
      inputstyle      =   1
      maxlength       =   0
      maxvalue        =   999999
      scrollbars      =   0
      tabonenter      =   0   'False
      text            =   ""
      id              =   ""
      fixlength       =   0
      textfont        =   "frmEMSS707.frx":16A8
      textfont        =   "frmEMSS707.frx":16D4
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10470
      TabIndex        =   19
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   2400
      TabIndex        =   14
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS707"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private mAgrd As CGrdArray
Private mGrdData As CGridEX
Private mPassSearch As Boolean

Private Const MODULE_NAME = "frmEMSS707"
Private Const FORM_TITLE = "ตรวจสอบพัสดุคงคลังประจำปี"
Private Const SCREEN_ID = "EMSS707"

Private Const CH_COLUMN = 10
Private Const CH_PART_AUDIT_ID = 0 'รหัสอ้างอิงการตรวจสอบ
Private Const CH_ORG_ID = 1 ' รหัสอ้างอิงหน่วยงาน
Private Const CH_ORG_CODE = 2 ' รหัสหน่วยงาน
Private Const CH_ORG_NAME = 3 ' ชื่อหน่วยงาน
Private Const CH_BUDGET_TYPE = 4 ' รหัสประเภทเงินเครื่องจักร
Private Const CH_BUDGET_YEAR = 5 ' ปีงบประมาณ
Private Const CH_CREATE_USER = 6 ' ผู้สร้าง
Private Const CH_CREATE_DATETIME = 7 ' วันที่สร้าง
Private Const CH_UPDATE_USER = 8 ' ผู้ปรับปรุง
Private Const CH_UPDATE_DATETIME = 9 ' วันที่ปรับปรุง

Private mData(0 To CH_COLUMN - 1) As String

Private Const CS_PART_AUDIT_D_ID = 0
Private Const CS_PART_AUDIT_ID = 1
Private Const CS_PART_ID = 2
Private Const CS_PART_CODE = 3
Private Const CS_PART_NAME = 4
Private Const CS_MAKE_ID = 5
Private Const CS_MAKE_CODE = 6
Private Const CS_MAKE_NAME = 7
Private Const CS_UNIT_ID = 8
Private Const CS_UNIT_CODE = 9
Private Const CS_UNIT_SHORT_NAME = 10
Private Const CS_PART_TYPE_ID = 11
Private Const CS_PART_TYPE_CODE = 12
Private Const CS_PART_TYPE_NAME = 13
Private Const CS_REMAIN_QTY = 14
Private Const CS_PRICE = 15
Private Const CS_TOTAL_PRICE = 16
Private Const CS_STATUS_A = 17
Private Const CS_STATUS_B = 18
Private Const CS_STATUS_C = 19
Private Const CS_STATUS_D = 20
Private Const CS_STATUS_E = 21
Private Const CS_STATUS_F = 22
Private Const CS_REMARK = 23
   
Private Const C_Column = 26
Private Const C_SEQ = 0
Private Const C_PART_TYPE_NAME = 1 '   ชื่อประเภทพัสดุ
Private Const C_MAKE_CODE = 2 '  รหัสยี่ห้อพัสดุ
Private Const C_PART_CODE = 3 '  หมายเลขพัสดุ
Private Const C_PART_NAME = 4 '  ชื่อพัสดุ
Private Const C_REMAIN_QTY = 5 ' ยอดคงเหลือ
Private Const C_PRICE = 6 '   ราคาต่อหน่วย
Private Const C_TOTAL_PRICE = 7 '   ราคาต่อรวม
Private Const C_UNIT_SHORT_NAME = 8 '  คำย่อหน่วยนับพัสดุ
Private Const C_STATUS_A = 9 '   สภาพดี
Private Const C_STATUS_B = 10 '   สภาพชำรุด
Private Const C_STATUS_C = 11 '   สภาพเสื่อมคุณภาพ
Private Const C_STATUS_D = 12 '   สภาพสูญไป
Private Const C_STATUS_E = 13 '   สภาพเก็บไว้นานไม่นำไปใช้งาน
Private Const C_STATUS_F = 14 '   สภาพหมดความจำเป็นต้องใช้ในราชการ
Private Const C_REMARK = 15 '  ความเห็นของคณะกรรมการ
Private Const C_PART_AUDIT_D_ID = 16 '  รหัสอ้างอิงรายละเอียด
Private Const C_PART_AUDIT_ID = 17 ' รหัสอ้างอิงการตรวจสอบ
Private Const C_PART_ID = 18 ' รหัสอ้างอิงพัสดุ
Private Const C_MAKE_ID = 19 ' รหัสอ้างอิงยี่ห้อพัสดุ

Private Const C_MAKE_NAME = 20 '  ชื่อยี่ห้อพัสดุ
Private Const C_UNIT_ID = 21 ' รหัสอ้างอิงหน่วยนับพัสดุ
Private Const C_UNIT_CODE = 22 '  รหัสหน่วยนับพัสดุ
Private Const C_PART_TYPE_ID = 23 '  รหัสอ้างอิงประเภทพัสดุ
Private Const C_PART_TYPE_CODE = 24 '   รหัสประเภทพัสดุ
Private Const C_INV_ID = 25
   
Private Const CP_INV_ID = 0
Private Const CP_PART_TYPE_ID = 1
Private Const CP_PART_TYPE_CODE = 2
Private Const CP_PART_TYPE_NAME = 3
Private Const CP_PART_ID = 4
Private Const CP_PART_CODE = 5
Private Const CP_PART_NAME = 6
Private Const CP_MAKE_ID = 7
Private Const CP_MAKE_CODE = 8
Private Const CP_MAKE_NAME = 9
Private Const CP_BAL_FORWARD = 10
Private Const CP_RECEIVE_QTY = 11
Private Const CP_PAY_QTY = 12
Private Const CP_TOT_STOCK = 13
Private Const CP_PRICE = 14
Private Const CP_PART_SIZE = 15
Private Const CP_UNIT_ID = 16
Private Const CP_UNIT_CODE = 17
Private Const CP_UNIT_SHORT_NAME = 18

Private mMode As Enum_ScrMode
Private mSCREEN_NO As String
Private mTmp As String
Private mKeyLock As Boolean



Private Sub cmdAccept_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   If Not E7_PartYearEnd(pErrCode) Then
      GoTo BEFORE_EXIT
   End If
   Call SetButton(accept)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccept_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAssign_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "กำหนดสภาพดี"), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Call setStatusA

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAssign_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(index))
   
   Me.Enabled = True
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
'   mGrdData.Prompt_Add (C_STATUS_A + 1)
   mGrdData.Prompt_Add (C_STATUS_B + 1)
   mGrdData.Prompt_Add (C_STATUS_C + 1)
   mGrdData.Prompt_Add (C_STATUS_D + 1)
   mGrdData.Prompt_Add (C_STATUS_E + 1)
   mGrdData.Prompt_Add (C_STATUS_F + 1)
   mGrdData.Prompt_Add (C_REMARK + 1)
   
   Call CalculateStatusA
   
   mGrdData.Rebind
   
   Call SetButton(Edit)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CalculateStatusA(Optional ByVal pRow As Integer = 0)
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   If pRow = 0 Then
      For i = 1 To mAgrd.ItemCount
         If mAgrd(i, C_STATUS_B) = "" Then mAgrd(i, C_STATUS_B) = "0"
         If mAgrd(i, C_STATUS_C) = "" Then mAgrd(i, C_STATUS_C) = "0"
         If mAgrd(i, C_STATUS_D) = "" Then mAgrd(i, C_STATUS_D) = "0"
         If mAgrd(i, C_STATUS_E) = "" Then mAgrd(i, C_STATUS_E) = "0"
         If mAgrd(i, C_STATUS_F) = "" Then mAgrd(i, C_STATUS_F) = "0"
         mAgrd(i, C_STATUS_A) = Format_Number(CDbl(mAgrd(i, C_REMAIN_QTY)) - (CDbl(mAgrd(i, C_STATUS_B)) + CDbl(mAgrd(i, C_STATUS_C)) + CDbl(mAgrd(i, C_STATUS_D)) + CDbl(mAgrd(i, C_STATUS_E)) + CDbl(mAgrd(i, C_STATUS_F))), 0, False)
      Next i
   ElseIf pRow > 0 Then
      If mAgrd(pRow, C_STATUS_B) = "" Then mAgrd(pRow, C_STATUS_B) = "0"
      If mAgrd(pRow, C_STATUS_C) = "" Then mAgrd(pRow, C_STATUS_C) = "0"
      If mAgrd(pRow, C_STATUS_D) = "" Then mAgrd(pRow, C_STATUS_D) = "0"
      If mAgrd(pRow, C_STATUS_E) = "" Then mAgrd(pRow, C_STATUS_E) = "0"
      If mAgrd(pRow, C_STATUS_F) = "" Then mAgrd(pRow, C_STATUS_F) = "0"
      mAgrd(pRow, C_STATUS_A) = Format_Number(CDbl(mAgrd(pRow, C_REMAIN_QTY)) - (CDbl(mAgrd(pRow, C_STATUS_B)) + CDbl(mAgrd(pRow, C_STATUS_C)) + CDbl(mAgrd(pRow, C_STATUS_D)) + CDbl(mAgrd(pRow, C_STATUS_E)) + CDbl(mAgrd(pRow, C_STATUS_F))), 0, False)
      grdData.value(C_STATUS_A + 1) = mAgrd(pRow, C_STATUS_A)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateStatusA")
   Err.Raise gErrhandler.LastErrNo, "CalculateStatusA", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExcept_Click()
On Error GoTo ErrHandle
Dim pErrCode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If MsgBox("ต้องการยกเลิกตรวจสอบพัสดุคงคลังประจำปี หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI
      txtBGYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not E7_DelYearEnd(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      Call ClearField
      mAgrd.Clear
      mGrdData.Rebind
      Call SetButton(Initial)
   End If
   'Call SetButton(Except)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExcept_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdDate_Click()
'
'   Call ClickCalendar(mskDate)
'
'End Sub

Private Sub cmdExit_Click()
   
   Me.Hide
   Unload Me

End Sub

Public Function Login() As Boolean
    
   Login = True
   
End Function

Private Sub cmdPrint_Click()
 On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim mReport As clsRptEMSR705
   Set mReport = New clsRptEMSR705
   

   
'   mReport.C_FORM_NUMBER = "EMSS803"
   
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
'   Set mReport.SetCommitte = sDataCommitte
'   Set mReport.SetNoteHeader = sDataNoteHeader
   mReport.C_BUDGET_YEAR = txtBGYear.Text
   mReport.c_REPORT_ORG_ID = gUser.Org_ID
   
   If mAgrd.ItemCount = 0 Then
      mReport.c_ORG_CODE = txtOrgCode.Text
      mReport.c_ORG_NAME = txtOrgName.Text
      mReport.c_AUDIT_START_DATE = IIf(mskDate(0).Text <> gConstMskDate, mskDate(0).Text, "")
      mReport.c_AUDIT_END_DATE = IIf(mskDate(1).Text <> gConstMskDate, mskDate(1).Text, "")
      mReport.COMM1_NAME = cboCommittee1Name.Text
      mReport.COMM1_POS = txtCommittee1Pos.Text
      mReport.COMM2_NAME = cboCommittee2Name.Text
      mReport.COMM2_POS = txtCommittee2Pos.Text
      mReport.COMM3_NAME = cboCommittee3Name.Text
      mReport.COMM3_POS = txtCommittee3Pos.Text
   End If
   
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hWnd, True)
   End If
   Set mVSP = Nothing
   Set mReport = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintMin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call ShowSearch
'   cmdPrint.enabled = True
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowSearch()
On Error GoTo ErrHandle
   Dim frm As Object
   Dim pErrCode As Long
   Set frm = New frmEMSS718
   Load frm
   If frm.LoadSuccess Then
      mLock.UnlockUI
      frm.show vbModal
      mLock.lockUI
      If frm.Selected Then
         txtBGYear.Text = frm.BUDGET_YEAR
         If Not E7_GetYearEnd(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   Unload frm
   Call SetButton(Initial)
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowSearch")
   Err.Raise gErrhandler.LastErrNo, "ShowSearch", gErrhandler.LastErrMsg
End Sub

Private Sub cmdView_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Select Case index
      Case 0
         Call ShowSearch
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   If mMode = Initial Then
      mLock.UnlockUI
      If txtBGYear.Enabled Then
         txtBGYear.SetFocus
      End If
   End If
End Sub

Private Function E7_GetYearEnd(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData(0 To C_Column - 1) As String
Dim pData2() As String
Dim i As Long
Dim blnCondition As Boolean
Dim lngRowCount As Long, lngColCount As Long
Dim pServiceName As String
Dim pCode As String
Dim pMsgDetail As String
Dim strTmp As String
E7_GetYearEnd = False
blnCondition = False
mPassSearch = True
pSASD = gSASc.SASDAlloc
mAgrd.Clear
mGrdData.Rebind
For i = LBound(mData()) To UBound(mData())
   mData(i) = ""
Next i

If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
pServiceName = "E7_GetYearEnd"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

If Not CallService(gSASc, "E7_GetYearEnd", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'Check data
'12/11/2004 Suebsak
   pCode = SASDGetValue(gSASc, rcode, "RET_CODE")
   pCode = SASDGetValue(gSASc, rcode, "RET_CODE")
   If pCode = RET_DATA_NOT_FOUND Then
      pMsgDetail = lblYear.Caption & " " & txtBGYear.Text & vbNewLine & vbNewLine & "กรุณาจัดทำการตรวจสอบพัสดุคงคลังประจำปี ของปีงบประมาณ " & txtBGYear.Text & vbNewLine & "หรือ เปลี่ยนปีงบประมาณของการตรวจสอบพัสดุคงคลังประจำปี"
   Else
      pMsgDetail = ""
   End If
   
   If Not SASDShow_Return_Get(gSASc, rcode, Errcode, , , pMsgDetail) Then GoTo BEFORE_EXIT

mData(CH_PART_AUDIT_ID) = SASDGetValue(gSASc, rcode, "PART_AUDIT_ID")
mData(CH_ORG_ID) = SASDGetValue(gSASc, rcode, "ORG_ID")
mData(CH_ORG_CODE) = SASDGetValue(gSASc, rcode, "ORG_CODE")
mData(CH_ORG_NAME) = SASDGetValue(gSASc, rcode, "ORG_NAME")
mData(CH_BUDGET_TYPE) = SASDGetValue(gSASc, rcode, "BUDGET_TYPE")
mData(CH_BUDGET_YEAR) = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
mData(CH_CREATE_USER) = SASDGetValue(gSASc, rcode, "CREATE_USER")
mData(CH_CREATE_DATETIME) = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
mData(CH_UPDATE_USER) = SASDGetValue(gSASc, rcode, "UPDATE_USER")
mData(CH_UPDATE_DATETIME) = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")

strTmp = SASDGetValue(gSASc, rcode, "AUDIT_START_DATE")
mskDate(0).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
strTmp = SASDGetValue(gSASc, rcode, "AUDIT_END_DATE")
mskDate(1).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
cboCommittee1Name.Text = SASDGetValue(gSASc, rcode, "COMMITTEE1_NAME")
txtCommittee1Pos.Text = SASDGetValue(gSASc, rcode, "COMMITTEE1_POS")
cboCommittee2Name.Text = SASDGetValue(gSASc, rcode, "COMMITTEE2_NAME")
txtCommittee2Pos.Text = SASDGetValue(gSASc, rcode, "COMMITTEE2_POS")
cboCommittee3Name.Text = SASDGetValue(gSASc, rcode, "COMMITTEE3_NAME")
txtCommittee3Pos.Text = SASDGetValue(gSASc, rcode, "COMMITTEE3_POS")

lngRowCount = SASDGetValue(gSASc, rcode, row_count)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)

mAgrd.Clear
For i = 0 To lngRowCount - 1
   pData2 = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
   pData(C_SEQ) = i + 1
   pData(C_PART_AUDIT_D_ID) = pData2(CS_PART_AUDIT_D_ID)
   pData(C_PART_AUDIT_ID) = pData2(CS_PART_AUDIT_ID)
   pData(C_PART_ID) = pData2(CS_PART_ID)
   pData(C_PART_CODE) = pData2(CS_PART_CODE)
   pData(C_PART_NAME) = pData2(CS_PART_NAME)
   pData(C_MAKE_ID) = pData2(CS_MAKE_ID)
   pData(C_MAKE_CODE) = pData2(CS_MAKE_CODE)
   pData(C_MAKE_NAME) = pData2(CS_MAKE_NAME)
   pData(C_UNIT_ID) = pData2(CS_UNIT_ID)
   pData(C_UNIT_CODE) = pData2(CS_UNIT_CODE)
   pData(C_UNIT_SHORT_NAME) = pData2(CS_UNIT_SHORT_NAME)
   pData(C_PART_TYPE_ID) = pData2(CS_PART_TYPE_ID)
   pData(C_PART_TYPE_CODE) = pData2(CS_PART_TYPE_CODE)
   pData(C_PART_TYPE_NAME) = pData2(CS_PART_TYPE_NAME)
   pData(C_REMAIN_QTY) = pData2(CS_REMAIN_QTY)
   pData(C_PRICE) = pData2(CS_PRICE)
   pData(C_TOTAL_PRICE) = pData2(CS_TOTAL_PRICE)
   pData(C_STATUS_A) = pData2(CS_STATUS_A)
   pData(C_STATUS_B) = pData2(CS_STATUS_B)
   pData(C_STATUS_C) = pData2(CS_STATUS_C)
   pData(C_STATUS_D) = pData2(CS_STATUS_D)
   pData(C_STATUS_E) = pData2(CS_STATUS_E)
   pData(C_STATUS_F) = pData2(CS_STATUS_F)
   pData(C_REMARK) = pData2(CS_REMARK)
   mAgrd.Add pData
Next i

mGrdData.Rebind
If Len(mData(CH_UPDATE_DATETIME)) > 0 Then
   txtDocDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
Else
   txtDocDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
End If

If mData(CH_ORG_CODE) <> "" Then
   txtOrgCode.Text = Left$(mData(CH_ORG_CODE), 3) & "-" & "00"
End If
If mData(CH_ORG_NAME) <> "" Then
   txtOrgName.Text = mData(CH_ORG_NAME)
End If

txtCreateDate.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), False))
txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), False))
txtCreateUser.Text = mData(CH_CREATE_USER)
txtUpdateUser.Text = mData(CH_UPDATE_USER)
E7_GetYearEnd = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_GetYearEnd")
   Err.Raise gErrhandler.LastErrNo, "E7_GetYearEnd", gErrhandler.LastErrMsg
End Function

Private Function E7_PartYearEnd(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData(0 To C_Column - 1) As String
Dim pData2() As String
Dim i As Long
Dim blnCondition As Boolean
Dim lngRowCount As Long, lngColCount As Long
Dim pServiceName As String
Dim lngRetCode As Long
Dim strRetMsg As String


E7_PartYearEnd = False
blnCondition = False
mPassSearch = True
pSASD = gSASc.SASDAlloc
mAgrd.Clear
mGrdData.Rebind
For i = LBound(mData()) To UBound(mData())
   mData(i) = ""
Next i

If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
pServiceName = "E7_PartYearEnd"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

If Not CallService(gSASc, "E7_PartYearEnd", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

Call SASDShow_Return_Get(gSASc, rcode, lngRetCode, strRetMsg, False)

If lngRetCode <> RET_OK And lngRetCode <> RET_DATA_NOT_FOUND Then
      GoTo BEFORE_EXIT
End If

lngRowCount = val(SASDGetValue(gSASc, rcode, row_count))
lngColCount = val(SASDGetValue(gSASc, rcode, COL_COUNT))

For i = 0 To lngRowCount - 1
   pData2 = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
   pData(C_SEQ) = i + 1
   pData(C_PART_AUDIT_D_ID) = ""
   pData(C_PART_AUDIT_ID) = ""
   pData(C_PART_ID) = pData2(CP_PART_ID)
   pData(C_PART_CODE) = pData2(CP_PART_CODE)
   pData(C_PART_NAME) = pData2(CP_PART_NAME)
   pData(C_MAKE_ID) = pData2(CP_MAKE_ID)
   pData(C_MAKE_CODE) = pData2(CP_MAKE_CODE)
   pData(C_MAKE_NAME) = pData2(CP_MAKE_NAME)
   pData(C_UNIT_ID) = pData2(CP_UNIT_ID)
   pData(C_UNIT_CODE) = pData2(CP_UNIT_CODE)
   pData(C_UNIT_SHORT_NAME) = pData2(CP_UNIT_SHORT_NAME)
   pData(C_PART_TYPE_ID) = pData2(CP_PART_TYPE_ID)
   pData(C_PART_TYPE_CODE) = pData2(CP_PART_TYPE_CODE)
   pData(C_PART_TYPE_NAME) = pData2(CP_PART_TYPE_NAME)
   pData(C_REMAIN_QTY) = pData2(CP_TOT_STOCK)
   pData(C_PRICE) = pData2(CP_PRICE)
   pData(C_TOTAL_PRICE) = val(pData2(CP_TOT_STOCK)) * val(pData2(CP_PRICE))
   mAgrd.Add pData
Next i

mGrdData.Rebind
E7_PartYearEnd = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_PartYearEnd")
   Err.Raise gErrhandler.LastErrNo, "E7_PartYearEnd", gErrhandler.LastErrMsg
   Resume
End Function

Private Function E7_InsYearEnd(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData(0 To C_Column - 1) As String
Dim pData2() As String
Dim i As Long
Dim blnCondition As Boolean
Dim lngRowCount As Long, lngColCount As Long
Dim pServiceName As String
Dim strTmp As String
E7_InsYearEnd = False
blnCondition = False
pSASD = gSASc.SASDAlloc
mAgrd.Clear
For i = LBound(mData()) To UBound(mData())
   mData(i) = ""
Next i

If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "AUDIT_START_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "AUDIT_END_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_NAME", Trim$(cboCommittee1Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_POS", Trim$(txtCommittee1Pos.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_NAME", Trim$(cboCommittee2Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_POS", Trim$(txtCommittee2Pos.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_NAME", Trim$(cboCommittee3Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_POS", Trim$(txtCommittee3Pos.Text)) Then GoTo BEFORE_EXIT

pServiceName = "E7_InsYearEnd"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

If Not CallService(gSASc, "E7_InsYearEnd", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

mData(CH_PART_AUDIT_ID) = SASDGetValue(gSASc, rcode, "PART_AUDIT_ID")
mData(CH_ORG_ID) = SASDGetValue(gSASc, rcode, "ORG_ID")
mData(CH_ORG_CODE) = SASDGetValue(gSASc, rcode, "ORG_CODE")
mData(CH_ORG_NAME) = SASDGetValue(gSASc, rcode, "ORG_NAME")
mData(CH_BUDGET_TYPE) = SASDGetValue(gSASc, rcode, "BUDGET_TYPE")
mData(CH_BUDGET_YEAR) = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
mData(CH_CREATE_USER) = SASDGetValue(gSASc, rcode, "CREATE_USER")
mData(CH_CREATE_DATETIME) = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
mData(CH_UPDATE_USER) = SASDGetValue(gSASc, rcode, "UPDATE_USER")
mData(CH_UPDATE_DATETIME) = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")

cboCommittee1Name.Text = SASDGetValue(gSASc, rcode, "COMMITTEE1_NAME")
txtCommittee1Pos.Text = SASDGetValue(gSASc, rcode, "COMMITTEE1_POS")
cboCommittee2Name.Text = SASDGetValue(gSASc, rcode, "COMMITTEE2_NAME")
txtCommittee2Pos.Text = SASDGetValue(gSASc, rcode, "COMMITTEE2_POS")
cboCommittee3Name.Text = SASDGetValue(gSASc, rcode, "COMMITTEE3_NAME")
txtCommittee3Pos.Text = SASDGetValue(gSASc, rcode, "COMMITTEE3_POS")

lngRowCount = SASDGetValue(gSASc, rcode, row_count)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)


For i = 0 To lngRowCount - 1
   pData2 = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
   pData(C_SEQ) = i + 1
   pData(C_PART_AUDIT_D_ID) = pData2(CS_PART_AUDIT_D_ID)
   pData(C_PART_AUDIT_ID) = pData2(CS_PART_AUDIT_ID)
   pData(C_PART_ID) = pData2(CS_PART_ID)
   pData(C_PART_CODE) = pData2(CS_PART_CODE)
   pData(C_PART_NAME) = pData2(CS_PART_NAME)
   pData(C_MAKE_ID) = pData2(CS_MAKE_ID)
   pData(C_MAKE_CODE) = pData2(CS_MAKE_CODE)
   pData(C_MAKE_NAME) = pData2(CS_MAKE_NAME)
   pData(C_UNIT_ID) = pData2(CS_UNIT_ID)
   pData(C_UNIT_CODE) = pData2(CS_UNIT_CODE)
   pData(C_UNIT_SHORT_NAME) = pData2(CS_UNIT_SHORT_NAME)
   pData(C_PART_TYPE_ID) = pData2(CS_PART_TYPE_ID)
   pData(C_PART_TYPE_CODE) = pData2(CS_PART_TYPE_CODE)
   pData(C_PART_TYPE_NAME) = pData2(CS_PART_TYPE_NAME)
   pData(C_REMAIN_QTY) = pData2(CS_REMAIN_QTY)
   pData(C_PRICE) = pData2(CS_PRICE)
   pData(C_TOTAL_PRICE) = pData2(CS_TOTAL_PRICE)
   pData(C_STATUS_A) = pData2(CS_STATUS_A)
   pData(C_STATUS_B) = pData2(CS_STATUS_B)
   pData(C_STATUS_C) = pData2(CS_STATUS_C)
   pData(C_STATUS_D) = pData2(CS_STATUS_D)
   pData(C_STATUS_E) = pData2(CS_STATUS_E)
   pData(C_STATUS_F) = pData2(CS_STATUS_F)
   pData(C_REMARK) = pData2(CS_REMARK)
   mAgrd.Add pData
Next i

mGrdData.Rebind
'If Len(mData(CH_UPDATE_DATETIME)) > 0 Then
   txtDocDate.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), True))
'Else
'   txtDocDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
'End If
If mData(CH_ORG_CODE) <> "" Then
   txtOrgCode.Text = Left$(mData(CH_ORG_CODE), 3) & "-" & "00"
End If
If mData(CH_ORG_NAME) <> "" Then
   txtOrgName.Text = mData(CH_ORG_NAME)
End If
txtCreateDate.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), False))
txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), False))
txtCreateUser.Text = mData(CH_CREATE_USER)
txtUpdateUser.Text = mData(CH_UPDATE_USER)

E7_InsYearEnd = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_InsYearEnd")
   Err.Raise gErrhandler.LastErrNo, "E7_InsYearEnd", gErrhandler.LastErrMsg
End Function

Private Function E7_UpdYearEnd(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData(0 To C_Column - 1) As String
Dim i As Long
Dim blnCondition As Boolean
Dim lngRowCount As Long, lngColCount As Long
Dim pServiceName As String
E7_UpdYearEnd = False
blnCondition = False
pSASD = gSASc.SASDAlloc

If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PART_AUDIT_ID", mData(CH_PART_AUDIT_ID)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "AUDIT_START_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "AUDIT_END_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_NAME", Trim$(cboCommittee1Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_POS", Trim$(txtCommittee1Pos.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_NAME", Trim$(cboCommittee2Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_POS", Trim$(txtCommittee2Pos.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_NAME", Trim$(cboCommittee3Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_POS", Trim$(txtCommittee3Pos.Text)) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "ROWS", mAgrd.ItemCount) Then GoTo BEFORE_EXIT
For i = 1 To mAgrd.ItemCount
   If i = grdData.row Then
      If Not SASDAddVar(gSASc, pSASD, "PART_AUDIT_D_ID[" & i - 1 & "]", mAgrd.data(i, C_PART_AUDIT_D_ID)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_A[" & i - 1 & "]", Change_To_Not_Have_Comma(grdData.value(1 + C_STATUS_A))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_B[" & i - 1 & "]", Change_To_Not_Have_Comma(grdData.value(1 + C_STATUS_B))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_C[" & i - 1 & "]", Change_To_Not_Have_Comma(grdData.value(1 + C_STATUS_C))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_D[" & i - 1 & "]", Change_To_Not_Have_Comma(grdData.value(1 + C_STATUS_D))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_E[" & i - 1 & "]", Change_To_Not_Have_Comma(grdData.value(1 + C_STATUS_E))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_F[" & i - 1 & "]", Change_To_Not_Have_Comma(grdData.value(1 + C_STATUS_F))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "REMARK[" & i - 1 & "]", grdData.value(1 + C_REMARK)) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "PART_AUDIT_D_ID[" & i - 1 & "]", mAgrd.data(i, C_PART_AUDIT_D_ID)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_A[" & i - 1 & "]", Change_To_Not_Have_Comma(mAgrd.data(i, C_STATUS_A))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_B[" & i - 1 & "]", Change_To_Not_Have_Comma(mAgrd.data(i, C_STATUS_B))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_C[" & i - 1 & "]", Change_To_Not_Have_Comma(mAgrd.data(i, C_STATUS_C))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_D[" & i - 1 & "]", Change_To_Not_Have_Comma(mAgrd.data(i, C_STATUS_D))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_E[" & i - 1 & "]", Change_To_Not_Have_Comma(mAgrd.data(i, C_STATUS_E))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STATUS_F[" & i - 1 & "]", Change_To_Not_Have_Comma(mAgrd.data(i, C_STATUS_F))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "REMARK[" & i - 1 & "]", mAgrd.data(i, C_REMARK)) Then GoTo BEFORE_EXIT
   End If
Next i
pServiceName = "E7_UpdYearEnd"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

If Not CallService(gSASc, "E7_UpdYearEnd", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

mData(CH_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER")
mData(CH_UPDATE_DATETIME) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME")
txtUpdateUser.Text = mData(CH_UPDATE_USER)
txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), False))

E7_UpdYearEnd = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_UpdYearEnd")
   Err.Raise gErrhandler.LastErrNo, "E7_UpdYearEnd", gErrhandler.LastErrMsg
End Function

Private Function Change_To_Not_Have_Comma(strTemp As String) As String
On Error GoTo ErrHandle
   If Trim$(strTemp) = "" Then
      Change_To_Not_Have_Comma = ""
      GoTo BEFORE_EXIT
   End If
      
   Change_To_Not_Have_Comma = Format_Number(Trim$(strTemp), 0, False)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_To_Not_Have_Comma")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Function E7_DelYearEnd(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pServiceName As String
E7_DelYearEnd = False

pSASD = gSASc.SASDAlloc

If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", mData(CH_BUDGET_YEAR)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PART_AUDIT_ID", mData(CH_PART_AUDIT_ID)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", mData(CH_BUDGET_TYPE)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
pServiceName = "E7_DelYearEnd"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

If Not CallService(gSASc, "E7_DelYearEnd", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
E7_DelYearEnd = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_DelYearEnd")
   Err.Raise gErrhandler.LastErrNo, "E7_DelYearEnd", gErrhandler.LastErrMsg
End Function

Private Sub GridInit()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mGrdData = New CGridEX
Set mAgrd = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 3, jgexAlignCenter) 'CONST_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 5, jgexAlignLeft) 'CONST_PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อพัสดุ", 5, jgexAlignCenter) 'CONST_PART_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 6, jgexAlignLeft) 'CONST_QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 6, jgexAlignLeft) 'CONST_UNIT_SHORT_NAME

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 5, jgexAlignRight) 'CONST_MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 6, jgexAlignRight) 'CONST_PART_TYPE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 5, jgexAlignRight) 'CONST_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 5, jgexAlignCenter) 'CONST_PART_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สภาพดี", 5, jgexAlignRight)  'CONST_MAKE_ID

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "สภาพชำรุด", 5, jgexAlignRight) 'CONST_MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "เสื่อมคุณภาพ", 5, jgexAlignRight) 'CONST_UNIT_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "สูญไป", 5, jgexAlignRight) 'CONST_UNIT_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "เก็บไว้นาน" & vbCrLf & "ไม่นำไปใช้งาน", 12, jgexAlignRight) 'CONST_PART_TYPE_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมดความจำเป็น" & vbCrLf & "ต้องใช้ในราชการ", 12, jgexAlignRight) 'CONST_PART_TYPE_NAME

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ความเห็นของ" & vbCrLf & "คณะกรรมการฯ", 12, jgexAlignLeft) 'CONST_PART_TYPE_NAME

   m_TotalWidth = 50

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mAgrd.Init(C_Column)
   Call mGrdData.InitObject(grdData, mAgrd, , False)
   Call mGrdData.Rebind

   mGrdData.AutoSortColumn = True
   mGrdData.NotColumnResize = True
   
   mGrdData.ColumnFormat(C_REMAIN_QTY + 1) = cfNumber
   mGrdData.ColumnFormat(C_PRICE + 1) = cfNumberFloat
   mGrdData.ColumnFormat(C_TOTAL_PRICE + 1) = cfNumberFloat
'   mGrdData.ColumnFormat(C_STATUS_A + 1) = cfNumber
   mGrdData.ColumnFormat(C_STATUS_B + 1) = cfNumber
   mGrdData.ColumnFormat(C_STATUS_C + 1) = cfNumber
   mGrdData.ColumnFormat(C_STATUS_D + 1) = cfNumber
   mGrdData.ColumnFormat(C_STATUS_E + 1) = cfNumber
   mGrdData.ColumnFormat(C_STATUS_F + 1) = cfNumber
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridInit")
   Err.Raise gErrhandler.LastErrNo, "GridInit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Set mAgrd = New CGrdArray
   Set mGrdData = New CGridEX

   
   Call GridInit
   Call ClearField
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   
   cmdAccept.tag = "CONFIRM"
   cmdExcept.tag = "CANCEL"
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdView(0).tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   
   Call SetTagPermission(Me)
   Call InitForm_Style(Me, True, True, True)
   Call SetButton(Initial)
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.Org_Name
   
   cboCommittee1Name.Clone = gCboOfficer
   cboCommittee1Name.LockLevel = cbsOffice
   
   cboCommittee2Name.Clone = gCboOfficer
   cboCommittee2Name.LockLevel = cbsOffice
   
   cboCommittee3Name.Clone = gCboOfficer
   cboCommittee3Name.LockLevel = cbsOffice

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   Dim pErrCode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mMode = accept Then
      Call ClearField
      Call GridInit
   ElseIf mMode = Except Or mMode = Edit Then
      Set mAgrd = New CGrdArray
      Set mGrdData = New CGridEX
      Call GridInit
      If Not E7_GetYearEnd(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
   End If
   Call SetButton(Initial)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   Select Case mMode
      Case accept
         If Not Validate Then
            GoTo BEFORE_EXIT
         End If
         
         If Not E7_InsYearEnd(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
'         If Not E7_GetYearEnd(pErrCode) Then
'            GoTo BEFORE_EXIT
'         End If
      Case Except
         If Not E7_DelYearEnd(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
         Call ClearField
         mAgrd.Clear
         mGrdData.Rebind
      Case Edit
         If Not chkSumStatus Then
            GoTo BEFORE_EXIT
         End If
         
         If Not Validate Then
            GoTo BEFORE_EXIT
         End If
         
         If Not E7_UpdYearEnd(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
         Set mAgrd = New CGrdArray
         Set mGrdData = New CGridEX
         Call GridInit
         If Not E7_GetYearEnd(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
   End Select
   Call SetButton(Initial)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub setGridForEdit()

   mGrdData.Prompt_Clear
'   Call mGrdData.Prompt_Add(C_STATUS_A + 1)
   Call mGrdData.Prompt_Add(C_STATUS_B + 1)
   Call mGrdData.Prompt_Add(C_STATUS_C + 1)
   Call mGrdData.Prompt_Add(C_STATUS_D + 1)
   Call mGrdData.Prompt_Add(C_STATUS_E + 1)
   Call mGrdData.Prompt_Add(C_STATUS_F + 1)
   Call mGrdData.Prompt_Add(C_REMARK + 1)
   
End Sub
Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   mMode = p_iActMode
    Select Case p_iActMode
        Case Initial
            mGrdData.Prompt_Clear
            cmdAccept.Enabled = True And EnableByPerm(cmdAccept)
            cmdExcept.Enabled = True And EnableByPerm(cmdExcept)
            cmdEdit.Enabled = True And EnableByPerm(cmdEdit)
            txtBGYear.Enabled = True And EnableByPerm(cmdSearch)
            cmdView(0).Enabled = True And EnableByPerm(cmdSearch)
            cmdPrint.Enabled = True And EnableByPerm(cmdPrint)
            
            mskDate(0).Enabled = False
            cmdDate(0).Enabled = False
            mskDate(1).Enabled = False
            cmdDate(1).Enabled = False
            cboCommittee1Name.Enabled = False
            txtCommittee1Pos.Enabled = False
            cboCommittee2Name.Enabled = False
            txtCommittee2Pos.Enabled = False
            cboCommittee3Name.Enabled = False
            txtCommittee3Pos.Enabled = False
            
            cmdAssign.Enabled = True
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            If mPassSearch Then
               If val(mData(CH_PART_AUDIT_ID)) > 0 Then
                  cmdAccept.Visible = False And cBoolTag(cmdAccept.tag)
                  cmdExcept.Visible = True And cBoolTag(cmdExcept.tag)
                  cmdEdit.Visible = True And cBoolTag(cmdEdit.tag)
                  cmdPrint.Visible = True And cBoolTag(cmdEdit.tag)
               Else
                  cmdAccept.Visible = True And cBoolTag(cmdAccept.tag)
                  cmdExcept.Visible = False And cBoolTag(cmdExcept.tag)
                  cmdEdit.Visible = False And cBoolTag(cmdEdit.tag)
                  cmdPrint.Visible = False
               End If
            Else
               cmdAccept.Visible = False
               cmdExcept.Visible = False
               cmdEdit.Visible = False
               cmdPrint.Visible = False
            End If
            cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
            cmdSearch.Visible = True
            cmdView(0).Enabled = cBoolTag(cmdSearch.tag)
            cmdView(0).Visible = True
            cmdCancel.Visible = False
            cmdSave.Visible = False
            cmdAssign.Visible = False
            cmdExit.Visible = True
            
            txtBGYear.Locked = False
                     
        Case accept
            mGrdData.Prompt_Clear
            
            txtBGYear.Locked = True
            cmdView(0).Enabled = False
            
            cmdAccept.Enabled = False
            cmdExcept.Enabled = False
                                                
            cmdAccept.Visible = True
            cmdExcept.Visible = False
                        
            cmdAssign.Enabled = True
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
                        
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdAssign.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            mskDate(1).Enabled = True
            cmdDate(1).Enabled = True
            cboCommittee1Name.Enabled = True
            txtCommittee1Pos.Enabled = True
            cboCommittee2Name.Enabled = True
            txtCommittee2Pos.Enabled = True
            cboCommittee3Name.Enabled = True
            txtCommittee3Pos.Enabled = True
            
        Case Except
            mGrdData.Prompt_Clear
            
            cmdAccept.Visible = False
            cmdExcept.Enabled = False
            cmdEdit.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdAssign.Enabled = True
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAssign.Visible = True
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            mskDate(1).Enabled = True
            cmdDate(1).Enabled = True
            cboCommittee1Name.Enabled = True
            txtCommittee1Pos.Enabled = True
            cboCommittee2Name.Enabled = True
            txtCommittee2Pos.Enabled = True
            cboCommittee3Name.Enabled = True
            txtCommittee3Pos.Enabled = True
        
        Case Edit
        
            Call setGridForEdit
            
            cmdAccept.Visible = False
            cmdExcept.Visible = False
            cmdEdit.Enabled = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdAssign.Enabled = True And (mAgrd.ItemCount > 0)
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAssign.Visible = True And (mAgrd.ItemCount > 0)
            cmdSave.Visible = True
            cmdCancel.Visible = True
            cmdExit.Visible = False
            
            txtBGYear.Locked = True
            cmdView(0).Enabled = False
         
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            mskDate(1).Enabled = True
            cmdDate(1).Enabled = True
            cboCommittee1Name.Enabled = True
            txtCommittee1Pos.Enabled = True
            cboCommittee2Name.Enabled = True
            txtCommittee2Pos.Enabled = True
            cboCommittee3Name.Enabled = True
            txtCommittee3Pos.Enabled = True
            
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   mPassSearch = False
   txtBGYear.Text = ""
   txtDocDate.Text = ""
   txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.Org_Name
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   cboCommittee1Name.Text = ""
   txtCommittee1Pos.Text = ""
   cboCommittee2Name.Text = ""
   txtCommittee2Pos.Text = ""
   cboCommittee3Name.Text = ""
   txtCommittee3Pos.Text = ""
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdData = Nothing
   Set frmEMSS707 = Nothing
   frmMainMenu.show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_AfterColEdit(ByVal ColIndex As Integer)
On Error GoTo ErrHandle
   
   mGrdData.RefreshRowIndex (grdData.row)
'   mGrdData.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_AfterColEdit")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Change()
On Error GoTo ErrHandle
   
   Dim COL As Integer
   
   If grdData.COL = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   COL = grdData.COL - 1
   If COL <> C_STATUS_B And COL <> C_STATUS_C And COL <> C_STATUS_D And COL <> C_STATUS_E And COL <> C_STATUS_F Then
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(grdData.value(grdData.COL)) And Not grdData.value(grdData.COL) = "" Then
      grdData.value(grdData.COL) = mAgrd(grdData.row, grdData.COL - 1)
      GoTo BEFORE_EXIT
   End If

   mAgrd(grdData.row, grdData.COL - 1) = grdData.value(grdData.COL)
   Call CalculateStatusA(grdData.row)
   
   If CDbl(mAgrd.data(grdData.row, C_STATUS_A)) < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "สภาพดี", " เนื่องจากมีค่าติดลบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      grdData.value(grdData.COL) = SmartIIf(Len(mTmp) = 0, "0", mTmp)
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

If grdData.COL = 0 Then
      GoTo BEFORE_EXIT
   End If

   If grdData.COL >= C_STATUS_B And grdData.COL <= C_STATUS_F Then
      If Not ((KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Or KeyAscii = vbKeyBack) Then
         KeyAscii = 0
         GoTo BEFORE_EXIT
      End If
   End If
   
   mTmp = mAgrd(grdData.row, grdData.COL - 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBGYear_Change()
On Error GoTo ErrHandle

   txtDocDate.Text = ""
   txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.Org_Name
   mAgrd.Clear
   mGrdData.Rebind
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateDate.Text = ""
   txtUpdateUser.Text = ""
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboCommittee1Name.Text = ""
   txtCommittee1Pos.Text = ""
   cboCommittee2Name.Text = ""
   txtCommittee2Pos.Text = ""
   cboCommittee3Name.Text = ""
   txtCommittee3Pos.Text = ""
   
   mPassSearch = False
   Call SetButton(Initial)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBGYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBGYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   If KeyAscii = vbKeyReturn Then
   
      If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
   
'      If Len(Trim$(txtBGYear.Text)) = 0 Then
'         Call MsgBox(GetMsg(Missing_Data, lblYear.Caption))
'         mLock.UnlockUI
'         txtBGYear.SetFocus
'         GoTo BEFORE_EXIT
'      End If
      If Not EmsValidate_BudgetYear(txtBGYear.Text, , True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(txtBGYear)
         GoTo BEFORE_EXIT
      End If
      Call E7_GetYearEnd(pErrCode)
      Call SetButton(Initial)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBGYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub setStatusA()
On Error GoTo ErrHandle
   Dim i As Long
   
   For i = 1 To mAgrd.ItemCount
      mAgrd.data(i, C_STATUS_A) = mAgrd.data(i, C_REMAIN_QTY)
      mAgrd.data(i, C_STATUS_B) = "0"
      mAgrd.data(i, C_STATUS_C) = "0"
      mAgrd.data(i, C_STATUS_D) = "0"
      mAgrd.data(i, C_STATUS_E) = "0"
      mAgrd.data(i, C_STATUS_F) = "0"
   Next i
   mGrdData.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setStatusA")
   Err.Raise gErrhandler.LastErrNo, "setStatusA", gErrhandler.LastErrMsg
End Sub

Private Function chkSumStatus() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim mTotal As Long
   Dim mSum As Long

   chkSumStatus = False
   For i = 1 To mAgrd.ItemCount
      If (Len(mAgrd.data(i, C_STATUS_A)) > 6) Or (Len(mAgrd.data(i, C_STATUS_B)) > 6) Or (Len(mAgrd.data(i, C_STATUS_C)) > 6) Or (Len(mAgrd.data(i, C_STATUS_D)) > 6) Or (Len(mAgrd.data(i, C_STATUS_E)) > 6) Or (Len(mAgrd.data(i, C_STATUS_F)) > 6) Then
         'Call GetResMsg(0, GetMsg(Invalid_Data, "ผลรวมของสภาพทั้งหมด", " เนื่องจาก ผลรวมเป็น " & CStr(mSum) & " ซึ่งมากกว่า ยอดคงเหลือ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         MsgBox "ข้อมูล ผลรวมของสภาพทั้งหมด ไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION
         If grdData.Enabled = False Then grdData.Enabled = True
         Me.Enabled = True
         grdData.SetFocus
         grdData.row = i
         GoTo BEFORE_EXIT
      End If
      
      If mAgrd.data(i, C_STATUS_A) = "" Then mAgrd.data(i, C_STATUS_A) = "0"
      If mAgrd.data(i, C_STATUS_B) = "" Then mAgrd.data(i, C_STATUS_B) = "0"
      If mAgrd.data(i, C_STATUS_C) = "" Then mAgrd.data(i, C_STATUS_C) = "0"
      If mAgrd.data(i, C_STATUS_D) = "" Then mAgrd.data(i, C_STATUS_D) = "0"
      If mAgrd.data(i, C_STATUS_E) = "" Then mAgrd.data(i, C_STATUS_E) = "0"
      If mAgrd.data(i, C_STATUS_F) = "" Then mAgrd.data(i, C_STATUS_F) = "0"
      
      Call grdData.RefreshRowIndex(grdData.row)
      
      mSum = CLng(mAgrd.data(i, C_STATUS_A))
      mSum = mSum + CLng(mAgrd.data(i, C_STATUS_B))
      mSum = mSum + CLng(mAgrd.data(i, C_STATUS_C))
      mSum = mSum + CLng(mAgrd.data(i, C_STATUS_D))
      mSum = mSum + CLng(mAgrd.data(i, C_STATUS_E))
      mSum = mSum + CLng(mAgrd.data(i, C_STATUS_F))
      mTotal = CLng(mAgrd.data(i, C_REMAIN_QTY))
      
      If mTotal < mSum Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ผลรวมของสภาพทั้งหมด", " เนื่องจาก ผลรวมเป็น " & CStr(mSum) & " ซึ่งมากกว่า ยอดคงเหลือ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         If grdData.Enabled = False Then grdData.Enabled = True
         Me.Enabled = True
         grdData.SetFocus
         grdData.row = i
         GoTo BEFORE_EXIT
      End If
   Next i
   chkSumStatus = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkSumStatus")
   Err.Raise gErrhandler.LastErrNo, "chkSumStatus", gErrhandler.LastErrMsg
End Function

Private Sub cboCommittee1Name_Click()
   txtCommittee1Pos.Text = cboCommittee1Name.Text2
End Sub

Private Sub cboCommittee1Name_Change()
   txtCommittee1Pos.Text = cboCommittee1Name.Text2
End Sub

Private Sub cboCommittee2Name_Click()
   txtCommittee2Pos.Text = cboCommittee2Name.Text2
End Sub

Private Sub cboCommittee2Name_Change()
   txtCommittee2Pos.Text = cboCommittee2Name.Text2
End Sub

Private Sub cboCommittee3Name_Click()
   txtCommittee3Pos.Text = cboCommittee3Name.Text2
End Sub

Private Sub cboCommittee3Name_Change()
   txtCommittee3Pos.Text = cboCommittee3Name.Text2
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   Validate = False
   
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่เริ่มการตรวจสอบ (จาก)") Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "วันที่เริ่มการตรวจสอบ (ถึง)") Then
      Me.Enabled = True
      If mskDate(1).Enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่เริ่มการตรวจสอบ (จาก)", "วันที่เริ่มการตรวจสอบ (ถึง)") Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Dim i As Integer
   For i = 0 To mAgrd.ItemCount - 1
      If Len(Trim$(mAgrd.data(i, C_REMARK))) > 250 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ความเห็นของคณะกรรมการ", " [ต้องไม่เกิน 250 ตัวอักษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         grdData.SetFocus
         grdData.row = i
         grdData.COL = C_REMARK + 1
         GoTo BEFORE_EXIT
      End If
   Next i
   
   If GetLenght(cboCommittee1Name.Text) > 0 Or GetLenght(txtCommittee1Pos.Text) > 0 Then
      If Not EmsValidate_Lengh(cboCommittee1Name.Text, "ชื่อ" & lblComittee1.Caption, 1, 100, True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(cboCommittee1Name)
         GoTo BEFORE_EXIT
      End If
      
      If Not EmsValidate_Lengh(txtCommittee1Pos.Text, "ตำแหน่ง" & lblComittee1.Caption, 1, 100, True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(txtCommittee1Pos)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If GetLenght(cboCommittee2Name.Text) > 0 Or GetLenght(txtCommittee2Pos.Text) > 0 Then
      If Not EmsValidate_Lengh(cboCommittee2Name.Text, "ชื่อ" & lblCommittee2.Caption, 1, 100, True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(cboCommittee2Name)
         GoTo BEFORE_EXIT
      End If
      
      If Not EmsValidate_Lengh(txtCommittee2Pos.Text, "ตำแหน่ง" & lblCommittee2.Caption, 1, 100, True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(txtCommittee2Pos)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If GetLenght(cboCommittee3Name.Text) > 0 Or GetLenght(txtCommittee3Pos.Text) > 0 Then
      If Not EmsValidate_Lengh(cboCommittee3Name.Text, "ชื่อ" & lblCommittee3.Caption, 1, 100, True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(cboCommittee3Name)
         GoTo BEFORE_EXIT
      End If
      
      If Not EmsValidate_Lengh(txtCommittee3Pos.Text, "ตำแหน่ง" & lblCommittee3.Caption, 1, 100, True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(txtCommittee3Pos)
         GoTo BEFORE_EXIT
      End If
   End If
   
   Set cls = New clsValidateCboOfficer
   Call cls.AddCombo(cboCommittee1Name)
   Call cls.AddCombo(cboCommittee2Name)
   Call cls.AddCombo(cboCommittee3Name)
   
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function
