VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSB14 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSSB14.frx":0000
   ClientHeight    =   10995
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10995
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraF141 
      BackColor       =   &H00FFFFFF&
      Height          =   3500
      Left            =   90
      TabIndex        =   74
      Top             =   7140
      Width           =   11420
      Begin VB.CommandButton cmdF141Date 
         Height          =   300
         Left            =   7110
         Style           =   1  'Graphical
         TabIndex        =   78
         TabStop         =   0   'False
         Top             =   360
         Width           =   375
      End
      Begin VB.CommandButton cmdFineEndDate 
         Height          =   315
         Left            =   7110
         Style           =   1  'Graphical
         TabIndex        =   77
         TabStop         =   0   'False
         Top             =   2040
         Width           =   375
      End
      Begin VB.CommandButton cmdFineStartDate 
         Height          =   315
         Left            =   3705
         Style           =   1  'Graphical
         TabIndex        =   76
         TabStop         =   0   'False
         Top             =   2040
         Width           =   375
      End
      Begin VB.CommandButton cmdConsignDate 
         Height          =   315
         Left            =   3705
         Style           =   1  'Graphical
         TabIndex        =   75
         TabStop         =   0   'False
         Top             =   1620
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF141 
         Height          =   315
         Left            =   2550
         TabIndex        =   79
         Top             =   360
         Width           =   1935
         _extentx        =   3413
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0005
      End
      Begin MSMask.MaskEdBox mskF141Date 
         Height          =   300
         Left            =   5955
         TabIndex        =   80
         Top             =   360
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF141AuthTel 
         Height          =   315
         Left            =   5955
         TabIndex        =   81
         Top             =   2480
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0031
      End
      Begin EMS.SmartTextBox txtF141Subject 
         Height          =   315
         Left            =   2550
         TabIndex        =   82
         Top             =   780
         Width           =   7995
         _extentx        =   14102
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":005D
      End
      Begin EMS.SmartTextBox txtF141Inform 
         Height          =   315
         Left            =   2550
         TabIndex        =   83
         Top             =   1200
         Width           =   7995
         _extentx        =   14102
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0089
      End
      Begin EMS.SmartTextBox txtF141AuthSection 
         Height          =   315
         Left            =   2550
         TabIndex        =   84
         Top             =   2480
         Width           =   2295
         _extentx        =   4048
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":00B5
      End
      Begin MSMask.MaskEdBox mskFineEndDate 
         Height          =   315
         Left            =   5955
         TabIndex        =   85
         Top             =   2040
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskFineStartDate 
         Height          =   315
         Left            =   2550
         TabIndex        =   86
         Top             =   2040
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskConsignDate 
         Height          =   315
         Left            =   2550
         TabIndex        =   87
         Top             =   1620
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtTotFineDay 
         Height          =   315
         Left            =   9525
         TabIndex        =   88
         TabStop         =   0   'False
         Top             =   1620
         Width           =   1020
         _extentx        =   1799
         _extenty        =   556
         alignment       =   1
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":00E1
      End
      Begin EMS.SmartTextBox txtTotFineAmount 
         Height          =   315
         Left            =   8745
         TabIndex        =   89
         TabStop         =   0   'False
         Top             =   2040
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         alignment       =   1
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":010D
      End
      Begin EMS.SmartTextBox txtF141FinePerDay 
         Height          =   315
         Left            =   5955
         TabIndex        =   105
         Top             =   1620
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         alignment       =   1
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   2
         maxvalue        =   0
         maxlength       =   4
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0139
      End
      Begin VB.Label lblF141AuthSection 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยผู้จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1560
         TabIndex        =   104
         Top             =   2480
         Width           =   900
      End
      Begin VB.Label lblF141Inform 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เรียน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1365
         TabIndex        =   103
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label lblF141Subject 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เรื่อง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1365
         TabIndex        =   102
         Top             =   780
         Width           =   1095
      End
      Begin VB.Label lblF141AuthTel 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "โทร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5370
         TabIndex        =   101
         Top             =   2480
         Width           =   495
      End
      Begin VB.Label lblF141FinePerDayBath 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7845
         TabIndex        =   100
         Top             =   1620
         Width           =   495
      End
      Begin VB.Label lblF141Date 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5250
         TabIndex        =   99
         Top             =   360
         Width           =   615
      End
      Begin VB.Label lblF141 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1365
         TabIndex        =   98
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lblConsignDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ส่งมอบงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1365
         TabIndex        =   97
         Top             =   1620
         Width           =   1095
      End
      Begin VB.Label lblFineStartDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ตั้งแต่วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1350
         TabIndex        =   96
         Top             =   2040
         Width           =   1095
      End
      Begin VB.Label lblFineEndDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4950
         TabIndex        =   95
         Top             =   2040
         Width           =   915
      End
      Begin VB.Label lblF141FinePerDay 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปรับเป็นรายวัน วันละ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4380
         TabIndex        =   94
         Top             =   1620
         Width           =   1500
      End
      Begin VB.Label lblTotFineDayDate 
         BackStyle       =   0  'Transparent
         Caption         =   "วัน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10650
         TabIndex        =   93
         Top             =   1620
         Width           =   495
      End
      Begin VB.Label lblTotFineAmountBath 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10650
         TabIndex        =   92
         Top             =   2040
         Width           =   495
      End
      Begin VB.Label lblTotFineAmount 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รวมเป็นเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7845
         TabIndex        =   91
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label lblTotFineDay 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9060
         TabIndex        =   90
         Top             =   1620
         Width           =   375
      End
   End
   Begin VB.CommandButton cmdExitF140 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10500
      TabIndex        =   60
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancelF140 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10500
      TabIndex        =   61
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdSaveF140 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9240
      TabIndex        =   59
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdPrintF140 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4950
      TabIndex        =   58
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdDeleteF140 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2610
      TabIndex        =   57
      Top             =   6630
      Width           =   1200
   End
   Begin VB.Frame fraF140 
      BackColor       =   &H00FFFFFF&
      Height          =   3500
      Left            =   180
      TabIndex        =   25
      Top             =   2445
      Width           =   11420
      Begin VB.CommandButton cmdF140Date 
         Height          =   300
         Left            =   7110
         Style           =   1  'Graphical
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   360
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF140 
         Height          =   315
         Left            =   2550
         TabIndex        =   27
         Top             =   360
         Width           =   1935
         _extentx        =   3413
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0165
      End
      Begin MSMask.MaskEdBox mskF140Date 
         Height          =   300
         Left            =   5955
         TabIndex        =   28
         Top             =   360
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtContractNo 
         Height          =   315
         Left            =   2550
         TabIndex        =   29
         Top             =   1620
         Width           =   2295
         _extentx        =   4048
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0191
      End
      Begin EMS.SmartTextBox txtF140FinePerDay 
         Height          =   315
         Left            =   5955
         TabIndex        =   30
         Top             =   1620
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         alignment       =   1
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   2
         maxvalue        =   0
         maxlength       =   4
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":01BD
      End
      Begin EMS.SmartTextBox txtPayLoc 
         Height          =   315
         Left            =   2550
         TabIndex        =   31
         Top             =   2040
         Width           =   7005
         _extentx        =   12356
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":01E9
      End
      Begin EMS.SmartTextBox txtF140AuthTel 
         Height          =   315
         Left            =   5955
         TabIndex        =   32
         Top             =   2475
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0215
      End
      Begin EMS.SmartTextBox txtF140Subject 
         Height          =   315
         Left            =   2550
         TabIndex        =   33
         Top             =   780
         Width           =   7005
         _extentx        =   12356
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0241
      End
      Begin EMS.SmartTextBox txtF140Inform 
         Height          =   315
         Left            =   2550
         TabIndex        =   34
         Top             =   1200
         Width           =   7005
         _extentx        =   12356
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":026D
      End
      Begin EMS.SmartTextBox txtF140AuthSection 
         Height          =   315
         Left            =   2550
         TabIndex        =   35
         Top             =   2475
         Width           =   2295
         _extentx        =   4048
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0299
      End
      Begin VB.Label lblPayLoc 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ชำระ ณ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1365
         TabIndex        =   56
         Top             =   2040
         Width           =   1095
      End
      Begin VB.Label lblF140 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1365
         TabIndex        =   44
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lblF140Date 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5250
         TabIndex        =   43
         Top             =   360
         Width           =   615
      End
      Begin VB.Label lblContractNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปรับตามข้อกำหนดในสัญญาข้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   42
         Top             =   1620
         Width           =   2100
      End
      Begin VB.Label lblF140FinePerDay 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ปรับวันละ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4780
         TabIndex        =   41
         Top             =   1620
         Width           =   1095
      End
      Begin VB.Label lblF140FinePerDayBath 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7845
         TabIndex        =   40
         Top             =   1620
         Width           =   495
      End
      Begin VB.Label lblF140AuthTel 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "โทร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4770
         TabIndex        =   39
         Top             =   2475
         Width           =   1095
      End
      Begin VB.Label lblF140Subject 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เรื่อง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1365
         TabIndex        =   38
         Top             =   780
         Width           =   1095
      End
      Begin VB.Label lblF140Inform 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เรียน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1365
         TabIndex        =   37
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label lblF140AuthSection 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยผู้จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1560
         TabIndex        =   36
         Top             =   2475
         Width           =   900
      End
   End
   Begin VB.CommandButton cmdExitF141 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10500
      TabIndex        =   22
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancelF141 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10500
      TabIndex        =   24
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdSaveF141 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9240
      TabIndex        =   23
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdEditF140 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   21
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdDeleteF141 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2610
      TabIndex        =   20
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdPrintF141 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4950
      TabIndex        =   19
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdAddF140 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   90
      TabIndex        =   18
      Top             =   6630
      Width           =   1200
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6645
      Left            =   60
      TabIndex        =   0
      Top             =   -90
      Width           =   11655
      Begin EMS_Control.SmartTab tabMenu 
         Height          =   315
         Left            =   160
         TabIndex        =   53
         Top             =   2220
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   556
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.Frame fraHead 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1965
         Left            =   90
         TabIndex        =   1
         Top             =   180
         Width           =   11420
         Begin VB.OptionButton optSupplierC 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บริษัท"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   10470
            TabIndex        =   15
            Top             =   1200
            Width           =   1215
         End
         Begin VB.OptionButton optSupplierS 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ท่าน/ห้าง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   9210
            TabIndex        =   14
            Top             =   1200
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtF1281 
            Height          =   315
            Left            =   2040
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   120
            Width           =   2175
            _extentx        =   3836
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":02C5
         End
         Begin EMS.SmartTextBox txtRefDoc 
            Height          =   315
            Left            =   2040
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   480
            Width           =   2175
            _extentx        =   3836
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":02F1
         End
         Begin EMS.SmartTextBox txtF101 
            Height          =   315
            Left            =   2040
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   840
            Width           =   2175
            _extentx        =   3836
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":031D
         End
         Begin EMS.SmartTextBox txtSupplierName 
            Height          =   315
            Left            =   5430
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1200
            Width           =   3645
            _extentx        =   6429
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":0349
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2040
            TabIndex        =   17
            Top             =   1560
            Width           =   9135
            _extentx        =   16113
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   250
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":0375
         End
         Begin EMS.SmartTextBox txtF1281Date 
            Height          =   315
            Left            =   5430
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   120
            Width           =   1095
            _extentx        =   1931
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":03A1
         End
         Begin EMS.SmartTextBox txtF101Date 
            Height          =   315
            Left            =   5430
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   840
            Width           =   1095
            _extentx        =   1931
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":03CD
         End
         Begin EMS.SmartTextBox txtRefDocDate 
            Height          =   315
            Left            =   5430
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   480
            Width           =   1095
            _extentx        =   1931
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":03F9
         End
         Begin EMS.SmartTextBox txtExpireDate 
            Height          =   315
            Left            =   2040
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1095
            _extentx        =   1931
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSSB14.frx":0425
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   1275
            TabIndex        =   16
            Top             =   1560
            Width           =   675
         End
         Begin VB.Label lblSupplier 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ขาย"
            Height          =   195
            Left            =   4950
            TabIndex        =   12
            Top             =   1200
            Width           =   375
         End
         Begin VB.Label lblF128Date 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   4710
            TabIndex        =   10
            Top             =   840
            Width           =   615
         End
         Begin VB.Label lblExpireDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันสิ้นสุดการส่งมอบ"
            Height          =   195
            Left            =   600
            TabIndex        =   11
            Top             =   1200
            Width           =   1350
         End
         Begin VB.Label lblF128 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบขอซื้อ(พ.1-01) เลขที่"
            Height          =   195
            Left            =   435
            TabIndex        =   8
            Top             =   840
            Width           =   1515
         End
         Begin VB.Label lblRefDocDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   4710
            TabIndex        =   7
            Top             =   480
            Width           =   615
         End
         Begin VB.Label lblF1281Date 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4710
            TabIndex        =   4
            Top             =   120
            Width           =   615
         End
         Begin VB.Label lblRefDoc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สัญญาซื้อขายเลขที่"
            Height          =   195
            Left            =   690
            TabIndex        =   5
            Top             =   480
            Width           =   1260
         End
         Begin VB.Label lblF1281 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ใบตรวจรับเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   740
            TabIndex        =   2
            Top             =   120
            Width           =   1215
         End
      End
      Begin EMS.SmartTextBox txtUpdateDatetimeF140 
         Height          =   315
         Left            =   9750
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   6210
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         backcolor       =   14936298
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         forecolor       =   -2147483630
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0451
      End
      Begin EMS.SmartTextBox txtUpdateUserF140 
         Height          =   315
         Left            =   6435
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   6210
         Width           =   2205
         _extentx        =   3889
         _extenty        =   556
         backcolor       =   14936298
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         forecolor       =   -2147483630
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":047D
      End
      Begin EMS.SmartTextBox txtCreateUserF140 
         Height          =   315
         Left            =   690
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   6210
         Width           =   2205
         _extentx        =   3889
         _extenty        =   556
         backcolor       =   14936298
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         forecolor       =   -2147483630
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":04A9
      End
      Begin EMS.SmartTextBox txtCreateDatetimeF140 
         Height          =   315
         Left            =   3765
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   6210
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         backcolor       =   14936298
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         forecolor       =   -2147483630
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":04D5
      End
      Begin EMS.SmartTextBox txtUpdateDatetimeF141 
         Height          =   315
         Left            =   9750
         TabIndex        =   62
         TabStop         =   0   'False
         Top             =   6210
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         backcolor       =   14936298
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         forecolor       =   -2147483630
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0501
      End
      Begin EMS.SmartTextBox txtUpdateUserF141 
         Height          =   315
         Left            =   6435
         TabIndex        =   63
         TabStop         =   0   'False
         Top             =   6210
         Width           =   2205
         _extentx        =   3889
         _extenty        =   556
         backcolor       =   14936298
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         forecolor       =   -2147483630
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":052D
      End
      Begin EMS.SmartTextBox txtCreateUserF141 
         Height          =   315
         Left            =   690
         TabIndex        =   64
         TabStop         =   0   'False
         Top             =   6210
         Width           =   2205
         _extentx        =   3889
         _extenty        =   556
         backcolor       =   14936298
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         forecolor       =   -2147483630
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0559
      End
      Begin EMS.SmartTextBox txtCreateDatetimeF141 
         Height          =   315
         Left            =   3765
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   6210
         Width           =   1800
         _extentx        =   3175
         _extenty        =   556
         backcolor       =   14936298
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         forecolor       =   -2147483630
         fixlength       =   0
         textfont        =   "frmEMSSB14.frx":0585
      End
      Begin VB.Label lblUpdateUserF141 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5685
         TabIndex        =   69
         Top             =   6210
         Width           =   855
      End
      Begin VB.Label lblUpdateDatetimeF141 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8775
         TabIndex        =   68
         Top             =   6210
         Width           =   1095
      End
      Begin VB.Label lblCreateDatetimeF141 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   3045
         TabIndex        =   67
         Top             =   6210
         Width           =   1095
      End
      Begin VB.Label lblCreateUserF141 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   180
         TabIndex        =   66
         Top             =   6210
         Width           =   585
      End
      Begin VB.Label lblCreateUserF140 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   180
         TabIndex        =   52
         Top             =   6210
         Width           =   585
      End
      Begin VB.Label lblCreateDatetimeF140 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   3045
         TabIndex        =   51
         Top             =   6210
         Width           =   1095
      End
      Begin VB.Label lblUpdateDatetimeF140 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8775
         TabIndex        =   50
         Top             =   6210
         Width           =   1095
      End
      Begin VB.Label lblUpdateUserF140 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5685
         TabIndex        =   49
         Top             =   6210
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdAddF141 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   90
      TabIndex        =   54
      Top             =   6630
      Width           =   1200
   End
   Begin VB.CommandButton cmdEditF141 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   55
      Top             =   6630
      Width           =   1200
   End
End
Attribute VB_Name = "frmEMSSB14"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB14"
Private Const FORM_TITLE = "ข้อมูลการปรับ"
Private Const SCREEN_ID = "EMSSB14"
Private mSCREEN_NO As String

Private Const F140_TAB_NAME As String = "แจ้งการปรับตามสัญญาซื้อขาย/ใบสั่งซื้อ"
Private Const F141_TAB_NAME As String = "แจ้งการสงวนสิทธิ์การเรียกค่าปรับตามสัญญาซื้อขาย/ใบสั่งซื้อ"
Private Const F142_TAB_NAME As String = "แจ้งการปรับตามสัญญาจ้าง/ใบสั่งจ้าง"
Private Const F143_TAB_NAME As String = "แจ้งการสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง"

Private Const LABEL_REF_F109 As String = "อ้างอิงสัญญาเลขที่"
Private Const LABEL_REF_F128 As String = "อ้างอิง พ.1-28 เลขที่"

Private Const REF_TYPE_F109 As String = "1"
Private Const REF_TYPE_F128 As String = "2"

Private Const SUPPLIER_TYPE_S As String = "S"
Private Const SUPPLIER_TYPE_C As String = "C"

Private f140_141_service As clsF140_141_DAO
Private f140_141_data As clsF140_141_DTO

Private mLock As clsLockUI
Private mRemark As String
Private mFineAmt As String
Private mFineFlag As Boolean

Private FormModeF140 As Enum_ScrMode
Private FormModeF141 As Enum_ScrMode

Private debitStatus As String

Private blnVisFrame() As Boolean
Private blnPartTypeS As Boolean
Private blnFromEditMode As Boolean

Private Enum TAB_FORM
   TAB_F140 = 0
   TAB_F141
   TAB_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   PHEAD
   P140
   P141
   P141_AMT
End Enum

Public Property Let SET_DATA(ByVal val As clsF140_141_DTO)
   Set f140_141_data = val
End Property

Public Property Let SET_DEBIT_STATUS(ByVal val As String)
   debitStatus = val
End Property

'Public Property Get GET_BLN_EDIT_MODE() As Boolean
'   GET_BLN_EDIT_MODE = blnFromEditMode
'End Property
'
'Public Property Let SET_BLN_EDIT_MODE(ByVal val As Boolean)
'   blnFromEditMode = val
'End Property

Public Property Get GET_REMARK() As String
   GET_REMARK = mRemark
End Property

Public Property Get GET_FINE_AMOUNT() As String
   GET_FINE_AMOUNT = mFineAmt
End Property

Public Property Get GET_FINE_FLAG() As Boolean
   GET_FINE_FLAG = mFineFlag
End Property

Private Sub cmdAddF140_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call ClearUI(P140)
   
   FormModeF140 = Add
   Call SetFormMode(TAB_F140, FormModeF140)
   
   f140_141_data.SET_F140_SUBJECT = IIf(blnPartTypeS, F142_TAB_NAME, F140_TAB_NAME)
   
   Call SetUI(P140)
   Call SetFocusControl(txtF140)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddF140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddF141_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call ClearUI(P141)
   
   FormModeF141 = Add
   Call SetFormMode(TAB_F141, FormModeF141)
   
   If f140_141_data.GET_F140_ID <> "" And f140_141_data.GET_F141_ID = "" Then
      f140_141_data.SET_F141_FINE_PERDAY = f140_141_data.GET_F140_FINE_PERDAY
   End If
   
   f140_141_data.SET_F141_SUBJECT = IIf(blnPartTypeS, F143_TAB_NAME, F141_TAB_NAME)
   
   Call SetUI(P141)
   Call SetFocusControl(txtF141)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddF141_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelF140_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call ClearUI(P140)

   Select Case FormModeF140
      Case Enum_ScrMode.Add
         FormModeF140 = initial
         
      Case Enum_ScrMode.edit
         If Not GetFine(TAB_F140) Then GoTo BEFORE_EXIT
         
         Call SetUI(P140)
         
         FormModeF140 = Ready
   End Select
   
   If FormModeF141 = initial Or FormModeF141 = Ready Then Call SetUI(PHEAD)
   
   Call SetFormMode(TAB_F140, FormModeF140)
   Call SetFocusControl(tabMenu)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelF140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelF141_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call ClearUI(P141)

   Select Case FormModeF141
      Case Enum_ScrMode.Add
         FormModeF141 = initial
         
      Case Enum_ScrMode.edit
         If Not GetFine(TAB_F141) Then GoTo BEFORE_EXIT
         
         Call SetUI(P141)
         
         FormModeF141 = Ready
   End Select
   
   If FormModeF140 = initial Or FormModeF140 = Ready Then Call SetUI(PHEAD)
   
   Call SetFormMode(TAB_F141, FormModeF141)
   Call SetFocusControl(tabMenu)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelF141_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConsignDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call ClickCalendar(mskConsignDate)
   Call SetHighLightMaskEdBox(mskConsignDate)
   Call SetFocusControl(mskConsignDate)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConsignDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteF140_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm) _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteF140() Then GoTo BEFORE_EXIT
   
   Call ClearUI(P140)
   
   FormModeF140 = initial
   
   If f140_141_data.GET_F141_ID = "" Then
      If Not GetFine(TAB_F140) Then GoTo BEFORE_EXIT
      Call SetUI(PHEAD)
   End If
   
   Call SetFormMode(TAB_F140, FormModeF140)
   Call SetFocusControl(cmdAddF140)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteF140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteF141_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm) _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteF141() Then GoTo BEFORE_EXIT
   
   Call ClearUI(P141)
   
   FormModeF141 = initial
   
   If f140_141_data.GET_F140_ID = "" Then
      If Not GetFine(TAB_F141) Then GoTo BEFORE_EXIT
      Call SetUI(PHEAD)
   End If
   
   Call SetFormMode(TAB_F141, FormModeF141)
   Call SetFocusControl(cmdAddF141)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteF141_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditF140_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   FormModeF140 = edit
   Call SetFormMode(TAB_F140, FormModeF140)
   
   Call SetFocusControl(txtF140)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditF140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditF141_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   FormModeF141 = edit
   Call SetFormMode(TAB_F141, FormModeF141)
   
   Call SetFocusControl(txtF141)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditF141_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExitF140_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call ExitForm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExitF140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExitF141_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call ExitForm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExitF141_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF140Date_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call ClickCalendar(mskF140Date)
   Call SetHighLightMaskEdBox(mskF140Date)
   Call SetFocusControl(mskF140Date)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF140Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF141Date_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call ClickCalendar(mskF141Date)
   Call SetHighLightMaskEdBox(mskF141Date)
   Call SetFocusControl(mskF141Date)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF141Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFineEndDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call ClickCalendar(mskFineEndDate)
   Call SetHighLightMaskEdBox(mskFineEndDate)
   Call SetFocusControl(mskFineEndDate)
   
   Call CalculateF141Amt

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFineEndDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFineStartDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call ClickCalendar(mskFineStartDate)
   Call SetHighLightMaskEdBox(mskFineStartDate)
   Call SetFocusControl(mskFineStartDate)
   
   Call CalculateF141Amt

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFineStartDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintF140_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Dim retCode As Long
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB06
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB06
   
   Call Load(frmPrev)
   
   clsRpt.SET_F140_ID = f140_141_data.GET_F140_ID
   clsRpt.SET_VSP = frmPrev.mSVSP
   
   If Not clsRpt.Previews(retCode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPrev, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintF140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintF141_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Dim retCode As Long
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB07
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB07
   
   Call Load(frmPrev)
   
   clsRpt.SET_F141_ID = f140_141_data.GET_F141_ID
   clsRpt.SET_VSP = frmPrev.mSVSP
   
   If Not clsRpt.Previews(retCode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPrev, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintF141_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveF140_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   If Not Validate(TAB_F140) Then GoTo BEFORE_EXIT
   
   Call GetUI(TAB_F140)
   
   If Not SaveF140 Then GoTo BEFORE_EXIT
   If Not GetFine(TAB_F140) Then GoTo BEFORE_EXIT
         
   Call SetUI(PHEAD)
   Call SetUI(P140)
   
   FormModeF140 = Ready
   
   Call SetFormMode(TAB_F140, FormModeF140)
   Call SetFocusControl(txtF140)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveF140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveF141_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   If Not Validate(TAB_F141) Then GoTo BEFORE_EXIT
   
   Call GetUI(TAB_F141)
   
   If Not SaveF141 Then GoTo BEFORE_EXIT
   If Not GetFine(TAB_F141) Then GoTo BEFORE_EXIT
         
   Call SetUI(PHEAD)
   Call SetUI(P141)
   
   FormModeF141 = Ready
   
   Call SetFormMode(TAB_F141, FormModeF141)
   Call SetFocusControl(txtF141)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveF141_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskFineEndDate_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call CalculateF141Amt

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskFineEndDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskFineStartDate_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
    
   Call CalculateF141Amt

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskFineStartDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tabMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call SetFrameSelect(Index)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF141FinePerDay_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call CalculateF141Amt

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF141FinePerDay_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   Call Refresh_Tab_Control(Me)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   Call SetServiceCode
   
   Call InitForm_Style(Me, True, True, True)
   
   Call LoadControl
   Call SetUI
   
   FormModeF140 = IIf(f140_141_data.GET_F140_ID <> "", Ready, initial)
   FormModeF141 = IIf(f140_141_data.GET_F141_ID <> "", Ready, initial)
   
   Call SetFormMode(TAB_F140, FormModeF140)
   Call SetFormMode(TAB_F141, FormModeF141)
   
   Call SetFrameSelect(TAB_FORM.TAB_F140)
   
'   Call SetEnableUI
   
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

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Call SetTabIndex(optSupplierS, Index)
   Call SetTabIndex(optSupplierC, Index)
   Call SetTabIndex(txtRemark, Index)
   
   Call SetTabIndex(tabMenu, Index)
   
   Call SetTabIndex(txtF140, Index)
   Call SetTabIndex(mskF140Date, Index)
   Call SetTabIndex(cmdF140Date, Index)
   Call SetTabIndex(txtF140Subject, Index)
   Call SetTabIndex(txtF140Inform, Index)
   Call SetTabIndex(txtContractNo, Index)
   Call SetTabIndex(txtF140FinePerDay, Index)
   Call SetTabIndex(txtPayLoc, Index)
   Call SetTabIndex(txtF140AuthSection, Index)
   Call SetTabIndex(txtF140AuthTel, Index)
   
   Call SetTabIndex(cmdAddF140, Index)
   Call SetTabIndex(cmdEditF140, Index)
   Call SetTabIndex(cmdDeleteF140, Index)
   Call SetTabIndex(cmdPrintF140, Index)
   Call SetTabIndex(cmdSaveF140, Index)
   Call SetTabIndex(cmdCancelF140, Index)
   Call SetTabIndex(cmdExitF140, Index)
   
   Call SetTabIndex(txtF141, Index)
   Call SetTabIndex(mskF141Date, Index)
   Call SetTabIndex(cmdF141Date, Index)
   Call SetTabIndex(txtF141Subject, Index)
   Call SetTabIndex(txtF141Inform, Index)
   Call SetTabIndex(mskConsignDate, Index)
   Call SetTabIndex(cmdConsignDate, Index)
   Call SetTabIndex(txtF141FinePerDay, Index)
   Call SetTabIndex(mskFineStartDate, Index)
   Call SetTabIndex(cmdFineStartDate, Index)
   Call SetTabIndex(mskFineEndDate, Index)
   Call SetTabIndex(cmdFineEndDate, Index)
   Call SetTabIndex(txtF141AuthSection, Index)
   Call SetTabIndex(txtF141AuthTel, Index)
   
   Call SetTabIndex(cmdAddF141, Index)
   Call SetTabIndex(cmdEditF141, Index)
   Call SetTabIndex(cmdDeleteF141, Index)
   Call SetTabIndex(cmdPrintF141, Index)
   Call SetTabIndex(cmdSaveF141, Index)
   Call SetTabIndex(cmdCancelF141, Index)
   Call SetTabIndex(cmdExitF141, Index)
   
   Call SetTextBoxProperty(txtRemark, 250, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtF140, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF140Subject, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF140Inform, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtContractNo, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF140FinePerDay, 13, eCurrency, vbRightJustify, 99999999999.99)
   Call SetTextBoxProperty(txtPayLoc, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF140AuthSection, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF140AuthTel, 100, eNormal, vbLeftJustify)

   Call SetTextBoxProperty(txtF141, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF141Subject, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF141Inform, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF141FinePerDay, 13, eCurrency, vbRightJustify, 99999999999.99)
   Call SetTextBoxProperty(txtF141AuthSection, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF141AuthTel, 100, eNormal, vbLeftJustify)
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      blnPartTypeS = True
   End If
   
   mskF140Date.Text = gConstMskDate
   mskF141Date.Text = gConstMskDate
   mskConsignDate.Text = gConstMskDate
   mskFineStartDate.Text = gConstMskDate
   mskFineEndDate.Text = gConstMskDate

   cmdF140Date.Picture = LoadResPicture("CALENDAR", 0)
   cmdF141Date.Picture = LoadResPicture("CALENDAR", 0)
   cmdConsignDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdFineStartDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdFineEndDate.Picture = LoadResPicture("CALENDAR", 0)
   
   optSupplierS.BackColor = COLOR_BACKGROUND
   optSupplierC.BackColor = COLOR_BACKGROUND
   
   fraF140.BackColor = COLOR_TAB_PANEL
   fraF141.BackColor = COLOR_TAB_PANEL
   
   fraF141.Top = fraF140.Top
   fraF141.Left = fraF140.Left

   tabMenu.FixWidth = False
   tabMenu.TabStop = True
   
   Call tabMenu.AddMenu("แบบ" & IIf(blnPartTypeS, F142_TAB_NAME, F140_TAB_NAME))
   Call tabMenu.AddMenu("แบบ" & IIf(blnPartTypeS, F143_TAB_NAME, F141_TAB_NAME))
   Call tabMenu.ShowMenu
   
   ReDim blnVisFrame(TAB_FORM.TAB_COUNT) As Boolean
   
   Set f140_141_service = New clsF140_141_DAO
   'Set f140_141_data = New clsF140_141_DTO

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex(frmUI As control, ByRef Index As Integer, Optional ByVal TabStop As Boolean = True)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is Frame And _
      Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT

   If Index < 0 Then GoTo BEFORE_EXIT

   frmUI.tabIndex = Index
   frmUI.TabStop = TabStop

   Index = Index + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextBoxProperty(txtUI As SmartTextBox, _
                               ByVal maxLength As Integer, _
                               ByVal inputStyle As eInputStyle, _
                               ByVal alignMent As AlignmentConstants, _
                               Optional ByVal maxVal As String = gConstFormat_16Digit)
On Error GoTo ErrHandle

   txtUI.maxLength = maxLength
   txtUI.inputStyle = inputStyle
   txtUI.alignMent = alignMent

   If inputStyle = eNumberOnly Or inputStyle = eNumberHasComma Then
      If maxVal = gConstFormat_16Digit Then maxVal = gConstFormat_14
      txtUI.MaxValue = CLng(maxVal)
   ElseIf inputStyle = eCurrency Or inputStyle = eFloating Then
      txtUI.MaxValue = CDbl(maxVal)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextBoxProperty")
   Err.Raise gErrhandler.LastErrNo, "SetTextBoxProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormMode(ByVal tabSelect As TAB_FORM, ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   
   Dim blnInitReadyEx As Boolean
   Dim blnAddEditEx As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True

      Case Enum_ScrMode.Add
         blnAdd = True

      Case Enum_ScrMode.edit
         blnEdit = True

      Case Enum_ScrMode.Ready
         blnReady = True
   End Select
   
   If (FormModeF140 = initial Or FormModeF140 = Ready) And _
      (FormModeF141 = initial Or FormModeF141 = Ready) Then blnInitReadyEx = True
   If (FormModeF140 = Add Or FormModeF140 = edit) Or _
      (FormModeF141 = Add Or FormModeF141 = edit) Then blnAddEditEx = True
   
   optSupplierS.Enabled = blnAddEditEx
   optSupplierC.Enabled = blnAddEditEx
   txtRemark.Locked = blnInitReadyEx
   
   Select Case tabSelect
      Case TAB_FORM.TAB_F140
         txtF140.Locked = blnInit Or blnReady
         mskF140Date.Enabled = blnAdd Or blnEdit
         cmdF140Date.Enabled = blnAdd Or blnEdit
         txtF140Subject.Locked = blnInit Or blnReady
         txtF140Inform.Locked = blnInit Or blnReady
         txtContractNo.Locked = blnInit Or blnReady
         txtF140FinePerDay.Locked = blnInit Or blnReady
         txtPayLoc.Locked = blnInit Or blnReady
         txtF140AuthSection.Locked = blnInit Or blnReady
         txtF140AuthTel.Locked = blnInit Or blnReady
         
         cmdAddF140.Enabled = blnInit Or blnReady
         cmdEditF140.Enabled = blnReady
         cmdDeleteF140.Enabled = blnReady
         cmdPrintF140.Enabled = blnReady
         cmdSaveF140.Enabled = blnAdd Or blnEdit
         cmdCancelF140.Enabled = blnAdd Or blnEdit
         cmdExitF140.Enabled = blnInit Or blnReady
         
         Call SetButtonVisible(TAB_F141, FormModeF141)
         
      Case TAB_FORM.TAB_F141
         txtF141.Locked = blnInit Or blnReady
         mskF141Date.Enabled = blnAdd Or blnEdit
         cmdF141Date.Enabled = blnAdd Or blnEdit
         txtF141Subject.Locked = blnInit Or blnReady
         txtF141Inform.Locked = blnInit Or blnReady
         mskConsignDate.Enabled = blnAdd Or blnEdit
         cmdConsignDate.Enabled = blnAdd Or blnEdit
         txtF141FinePerDay.Locked = blnInit Or blnReady
         mskFineStartDate.Enabled = blnAdd Or blnEdit
         cmdFineStartDate.Enabled = blnAdd Or blnEdit
         mskFineEndDate.Enabled = blnAdd Or blnEdit
         cmdFineEndDate.Enabled = blnAdd Or blnEdit
         txtF141AuthSection.Locked = blnInit Or blnReady
         txtF141AuthTel.Locked = blnInit Or blnReady
         
         cmdAddF141.Enabled = blnInit Or blnReady
         cmdEditF141.Enabled = blnReady
         cmdDeleteF141.Enabled = blnReady
         cmdPrintF141.Enabled = blnReady
         cmdSaveF141.Enabled = blnAdd Or blnEdit
         cmdCancelF141.Enabled = blnAdd Or blnEdit
         cmdExitF141.Enabled = blnInit Or blnReady
         
         Call SetButtonVisible(TAB_F140, FormModeF140)
   End Select
   
   Call SetButtonVisible(tabSelect, Mode)
   
   tabMenu.Enabled = blnInit Or blnReady
   
   Call SetEnableServiceCode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonVisible(ByVal tabSelect As TAB_FORM, ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   
   Dim blnHaveF140 As Boolean
   Dim blnHaveF141 As Boolean
   
   Dim blnDebitStatus As Boolean
   
   Dim blnVisibleButton(TAB_FORM.TAB_COUNT) As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True

      Case Enum_ScrMode.Add
         blnAdd = True

      Case Enum_ScrMode.edit
         blnEdit = True

      Case Enum_ScrMode.Ready
         blnReady = True
   End Select
   
   If f140_141_data.GET_F140_ID <> "" Then blnHaveF140 = True
   If f140_141_data.GET_F141_ID <> "" Then blnHaveF141 = True
   
   If debitStatus <> DEBIT_STATUS_NO Then blnDebitStatus = True
   
   If tabMenu.Selected(CInt(tabSelect)) Then blnVisibleButton(tabSelect) = True  'blnFromEditMode

   Select Case tabSelect
      Case TAB_FORM.TAB_F140
         cmdAddF140.Visible = Not blnEdit And Not blnHaveF140 And blnVisibleButton(TAB_FORM.TAB_F140) And Not blnDebitStatus
         cmdEditF140.Visible = (blnEdit Or blnReady) And blnVisibleButton(TAB_FORM.TAB_F140) And Not blnDebitStatus
         cmdDeleteF140.Visible = blnReady And blnVisibleButton(TAB_FORM.TAB_F140) And Not blnDebitStatus
         cmdPrintF140.Visible = blnReady And blnVisibleButton(TAB_FORM.TAB_F140)
         cmdSaveF140.Visible = (blnAdd Or blnEdit) And blnVisibleButton(TAB_FORM.TAB_F140) And Not blnDebitStatus
         cmdCancelF140.Visible = (blnAdd Or blnEdit) And blnVisibleButton(TAB_FORM.TAB_F140) And Not blnDebitStatus
         cmdExitF140.Visible = (blnInit Or blnReady) And blnVisibleButton(TAB_FORM.TAB_F140) 'IIf(blnFromEditMode, blnVisibleButton(TAB_FORM.TAB_F140), True)
         
      Case TAB_FORM.TAB_F141
         cmdAddF141.Visible = Not blnEdit And Not blnHaveF141 And blnVisibleButton(TAB_FORM.TAB_F141) And Not blnDebitStatus
         cmdEditF141.Visible = (blnEdit Or blnReady) And blnVisibleButton(TAB_FORM.TAB_F141) And Not blnDebitStatus
         cmdDeleteF141.Visible = blnReady And blnVisibleButton(TAB_FORM.TAB_F141) And Not blnDebitStatus
         cmdPrintF141.Visible = blnReady And blnVisibleButton(TAB_FORM.TAB_F141)
         cmdSaveF141.Visible = (blnAdd Or blnEdit) And blnVisibleButton(TAB_FORM.TAB_F141) And Not blnDebitStatus
         cmdCancelF141.Visible = (blnAdd Or blnEdit) And blnVisibleButton(TAB_FORM.TAB_F141) And Not blnDebitStatus
         cmdExitF141.Visible = (blnInit Or blnReady) And blnVisibleButton(TAB_FORM.TAB_F141) 'IIf(blnFromEditMode, blnVisibleButton(TAB_FORM.TAB_F141), True)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonVisible")
   Err.Raise gErrhandler.LastErrNo, "SetButtonVisible", gErrhandler.LastErrMsg
End Sub

Private Sub SetServiceCode()
On Error GoTo ErrHandle
   
   Dim tmpServiceCode As String
   
   tmpServiceCode = "_140"
   
   cmdAddF140.tag = SERVICE_CODE_ADD & tmpServiceCode
   cmdEditF140.tag = SERVICE_CODE_EDIT & tmpServiceCode
   cmdDeleteF140.tag = SERVICE_CODE_DELETE & tmpServiceCode
   cmdPrintF140.tag = SERVICE_CODE_PRINT & tmpServiceCode
   
   tmpServiceCode = "_141"
   
   cmdAddF141.tag = SERVICE_CODE_ADD & tmpServiceCode
   cmdEditF141.tag = SERVICE_CODE_EDIT & tmpServiceCode
   cmdDeleteF141.tag = SERVICE_CODE_DELETE & tmpServiceCode
   cmdPrintF141.tag = SERVICE_CODE_PRINT & tmpServiceCode
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableServiceCode()
On Error GoTo ErrHandle
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   cmdAddF140.Enabled = IIf(cmdAddF140.Enabled, cBoolTag(cmdAddF140.tag), False)
   cmdEditF140.Enabled = IIf(cmdEditF140.Enabled, cBoolTag(cmdEditF140.tag), False)
   cmdDeleteF140.Enabled = IIf(cmdDeleteF140.Enabled, cBoolTag(cmdDeleteF140.tag), False)
   cmdPrintF140.Enabled = IIf(cmdPrintF140.Enabled, cBoolTag(cmdPrintF140.tag), False)
   
   cmdAddF141.Enabled = IIf(cmdAddF141.Enabled, cBoolTag(cmdAddF141.tag), False)
   cmdEditF141.Enabled = IIf(cmdEditF141.Enabled, cBoolTag(cmdEditF141.tag), False)
   cmdDeleteF141.Enabled = IIf(cmdDeleteF141.Enabled, cBoolTag(cmdDeleteF141.tag), False)
   cmdPrintF141.Enabled = IIf(cmdPrintF141.Enabled, cBoolTag(cmdPrintF141.tag), False)
   
   If Not mLock Is Nothing Then mLock.LockUI
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetEnableServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetEnableServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusControl(frmUI As control)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT
      
   If Not mLock Is Nothing Then mLock.UnlockUI
   If frmUI.Visible And frmUI.Enabled Then
      frmUI.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusControl")
   Err.Raise gErrhandler.LastErrNo, "SetFocusControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetFrameSelect(ByVal selectIndex As TAB_FORM)
On Error GoTo ErrHandle

   Dim i As Integer

   For i = 0 To tabMenu.MenuCount - 1
      blnVisFrame(i) = False
   Next

   blnVisFrame(selectIndex) = True
   
   tabMenu.Selected(CInt(selectIndex)) = True
   
   fraF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   fraF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   
   lblCreateUserF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   lblCreateDatetimeF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   lblUpdateUserF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   lblUpdateDatetimeF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   txtCreateUserF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   txtCreateDatetimeF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   txtUpdateUserF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   txtUpdateDatetimeF140.Visible = blnVisFrame(TAB_FORM.TAB_F140)
   
   lblCreateUserF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   lblCreateDatetimeF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   lblUpdateUserF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   lblUpdateDatetimeF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   txtCreateUserF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   txtCreateDatetimeF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   txtUpdateUserF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   txtUpdateDatetimeF141.Visible = blnVisFrame(TAB_FORM.TAB_F141)
   
   Call SetButtonVisible(TAB_FORM.TAB_F140, FormModeF140)
   Call SetButtonVisible(TAB_FORM.TAB_F141, FormModeF141)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFrameSelect")
   Err.Raise gErrhandler.LastErrNo, "SetFrameSelect", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateF141Amt()
On Error GoTo ErrHandle
   
   Dim fineDay As Integer
   Dim fineAmt As Double
   
   If Not AccValidate_Date(mskFineStartDate.Text, lblFineStartDate.Caption, _
                           True, False, False) Or _
      Not AccValidate_Date(mskFineEndDate.Text, lblFineEndDate.Caption, _
                           True, False, False) Then
      Call ClearUI(P141_AMT)
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(mskFineStartDate.Text, mskFineEndDate.Text) < 0 Then
      Call ClearUI(P141_AMT)
      GoTo BEFORE_EXIT
   End If
   
   fineDay = CDate(mskFineEndDate.Text) - CDate(mskFineStartDate.Text) + 1
   If fineDay < 1 Then fineDay = 1
   
   fineAmt = fineDay * val(UnFormat_Number(txtF141FinePerDay.Text))
   
   f140_141_data.SET_F141_FINE_DAY = CStr(fineDay)
   f140_141_data.SET_F141_FINE_AMOUNT = CStr(fineAmt)
   
   Call SetUI(P141_AMT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateF141Amt")
   Err.Raise gErrhandler.LastErrNo, "CalculateF141Amt", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableUI()
On Error GoTo ErrHandle

   txtRemark.Enabled = blnFromEditMode

   txtF140.Enabled = blnFromEditMode
   mskF140Date.BackColor = IIf(blnFromEditMode, COLOR_BACKGROUND, COLOR_DISABLED_TEXT)
   txtF140Subject.Enabled = blnFromEditMode
   txtF140Inform.Enabled = blnFromEditMode
   txtContractNo.Enabled = blnFromEditMode
   txtF140FinePerDay.Enabled = blnFromEditMode
   txtPayLoc.Enabled = blnFromEditMode
   txtF140AuthSection.Enabled = blnFromEditMode
   txtF140AuthTel.Enabled = blnFromEditMode

   txtF141.Enabled = blnFromEditMode
   mskF141Date.BackColor = IIf(blnFromEditMode, COLOR_BACKGROUND, COLOR_DISABLED_TEXT)
   txtF141Subject.Enabled = blnFromEditMode
   txtF141Inform.Enabled = blnFromEditMode
   mskConsignDate.BackColor = IIf(blnFromEditMode, COLOR_BACKGROUND, COLOR_DISABLED_TEXT)
   mskFineStartDate.BackColor = IIf(blnFromEditMode, COLOR_BACKGROUND, COLOR_DISABLED_TEXT)
   mskFineEndDate.BackColor = IIf(blnFromEditMode, COLOR_BACKGROUND, COLOR_DISABLED_TEXT)
   txtF141FinePerDay.Enabled = blnFromEditMode
   txtF141AuthSection.Enabled = blnFromEditMode
   txtF141AuthTel.Enabled = blnFromEditMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableUI")
   Err.Raise gErrhandler.LastErrNo, "SetEnableUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI(ByVal getType As TAB_FORM)
On Error GoTo ErrHandle

   f140_141_data.SET_REMARK = txtRemark.Text
   f140_141_data.SET_SUPPLIER_TYPE = IIf(optSupplierS.value, SUPPLIER_TYPE_S, _
                                     IIf(optSupplierC.value, SUPPLIER_TYPE_C, ""))
   
   Select Case getType
      Case TAB_FORM.TAB_F140
         f140_141_data.SET_F140_NO = txtF140.Text
         f140_141_data.SET_F140_DATE = DateDMY2YMD(mskF140Date.Text)
         f140_141_data.SET_F140_SUBJECT = txtF140Subject.Text
         f140_141_data.SET_F140_INFORM = txtF140Inform.Text
         f140_141_data.SET_F140_CONTRACT_NO = txtContractNo.Text
         f140_141_data.SET_F140_FINE_PERDAY = UnFormat_Number(txtF140FinePerDay.Text)
         f140_141_data.SET_F140_PAY_AT = txtPayLoc.Text
         f140_141_data.SET_F140_AUTH_SECTION = txtF140AuthSection.Text
         f140_141_data.SET_F140_AUTH_TEL = txtF140AuthTel.Text
      
      Case TAB_FORM.TAB_F141
         f140_141_data.SET_F141_NO = txtF141.Text
         f140_141_data.SET_F141_DATE = DateDMY2YMD(mskF141Date.Text)
         f140_141_data.SET_F141_SUBJECT = txtF141Subject.Text
         f140_141_data.SET_F141_INFORM = txtF141Inform.Text
         f140_141_data.SET_F141_CONSIGN_DATE = DateDMY2YMD(mskConsignDate.Text)
         f140_141_data.SET_F141_FINE_PERDAY = UnFormat_Number(txtF141FinePerDay.Text)
         f140_141_data.SET_F141_FINE_START_DATE = DateDMY2YMD(mskFineStartDate.Text)
         f140_141_data.SET_F141_FINE_END_DATE = DateDMY2YMD(mskFineEndDate.Text)
         f140_141_data.SET_F141_FINE_DAY = UnFormat_Number(txtTotFineDay.Text, 0)
         f140_141_data.SET_F141_FINE_AMOUNT = UnFormat_Number(txtTotFineAmount.Text)
         f140_141_data.SET_F141_AUTH_SECTION = txtF141AuthSection.Text
         f140_141_data.SET_F141_AUTH_TEL = txtF141AuthTel.Text
   End Select
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal clearType As TYPE_UI = TYPE_UI.ALL, Optional ByVal byRecursive As Boolean = False)
On Error GoTo ErrHandle
   
   Select Case clearType
      Case TYPE_UI.ALL
         Call ClearUI(PHEAD, True)
         Call ClearUI(P140, True)
         Call ClearUI(P141, True)
         
         Call SetUI(ALL)
         
      Case TYPE_UI.PHEAD
         f140_141_data.SET_F1281_NO = ""
         f140_141_data.SET_F1281_DATE = ""
         f140_141_data.SET_REF_DOC_NO = ""
         f140_141_data.SET_REF_DOC_DATE = ""
         f140_141_data.SET_EXPIRE_DATE = ""
         f140_141_data.SET_SUPPLIER_NAME = ""
         f140_141_data.SET_REMARK = ""
         
         If Not byRecursive Then
            Call SetUI(PHEAD)
         End If
         
      Case TYPE_UI.P140
         f140_141_data.SET_F140_ID = ""
         f140_141_data.SET_F140_NO = ""
         f140_141_data.SET_F140_DATE = ""
         f140_141_data.SET_F140_SUBJECT = ""
         f140_141_data.SET_F140_INFORM = ""
         f140_141_data.SET_F140_CONTRACT_NO = ""
         f140_141_data.SET_F140_FINE_PERDAY = ""
         f140_141_data.SET_F140_PAY_AT = ""
         f140_141_data.SET_F140_AUTH_SECTION = ""
         f140_141_data.SET_F140_AUTH_TEL = ""
         f140_141_data.SET_F140_CREATE_USER = ""
         f140_141_data.SET_F140_CREATE_DATETIME = ""
         f140_141_data.SET_F140_UPDATE_USER = ""
         f140_141_data.SET_F140_UPDATE_DATETIME = ""
         
         If Not byRecursive Then
            Call SetUI(P140)
         End If
      
      Case TYPE_UI.P141
         f140_141_data.SET_F141_ID = ""
         f140_141_data.SET_F141_NO = ""
         f140_141_data.SET_F141_DATE = ""
         f140_141_data.SET_F141_SUBJECT = ""
         f140_141_data.SET_F141_INFORM = ""
         f140_141_data.SET_F141_CONSIGN_DATE = ""
         f140_141_data.SET_F141_FINE_PERDAY = ""
         f140_141_data.SET_F141_FINE_START_DATE = ""
         f140_141_data.SET_F141_FINE_END_DATE = ""
         f140_141_data.SET_F141_AUTH_SECTION = ""
         f140_141_data.SET_F141_AUTH_TEL = ""
         f140_141_data.SET_F141_CREATE_USER = ""
         f140_141_data.SET_F141_CREATE_DATETIME = ""
         f140_141_data.SET_F141_UPDATE_USER = ""
         f140_141_data.SET_F141_UPDATE_DATETIME = ""
         
         Call ClearUI(P141_AMT, True)
         
         If Not byRecursive Then
            Call SetUI(P141)
         End If
      
      Case TYPE_UI.P141_AMT
         f140_141_data.SET_F141_FINE_DAY = ""
         f140_141_data.SET_F141_FINE_AMOUNT = ""
         f140_141_data.SET_F141_TOTAL_FINE_AMOUNT = ""
         
         If Not byRecursive Then
            Call SetUI(P141_AMT)
         End If
   End Select
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal setType As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
 
   Select Case setType
      Case TYPE_UI.ALL
         Call SetUI(PHEAD)
         Call SetUI(P140)
         Call SetUI(P141)
      
      Case TYPE_UI.PHEAD
         txtF1281.Text = f140_141_data.GET_F1281_NO
         txtF1281Date.Text = ThaiDate(f140_141_data.GET_F1281_DATE)
         txtRefDoc.Text = f140_141_data.GET_REF_DOC_NO
         txtRefDocDate.Text = ThaiDate(f140_141_data.GET_REF_DOC_DATE)
         txtF101.Text = f140_141_data.GET_F101_NO
         txtF101Date.Text = ThaiDate(f140_141_data.GET_F101_DATE)
         txtExpireDate.Text = ThaiDate(f140_141_data.GET_EXPIRE_DATE)
         txtSupplierName.Text = f140_141_data.GET_SUPPLIER_NAME
         txtRemark.Text = f140_141_data.GET_REMARK
         
         Select Case f140_141_data.GET_REF_DOC_TYPE
            Case REF_TYPE_F109
               lblRefDoc.Caption = LABEL_REF_F109
               
            Case REF_TYPE_F128
               lblRefDoc.Caption = LABEL_REF_F128
         End Select
         
         Select Case f140_141_data.GET_SUPPLIER_TYPE
            Case SUPPLIER_TYPE_S
               optSupplierS.value = True
               optSupplierC.value = False
               
            Case SUPPLIER_TYPE_C
               optSupplierS.value = False
               optSupplierC.value = True
         End Select
      
      Case TYPE_UI.P140
         txtF140.Text = f140_141_data.GET_F140_NO
         mskF140Date.Text = ThaiDate(f140_141_data.GET_F140_DATE, , True)
         txtF140Subject.Text = f140_141_data.GET_F140_SUBJECT
         txtF140Inform.Text = f140_141_data.GET_F140_INFORM
         txtContractNo.Text = f140_141_data.GET_F140_CONTRACT_NO
         txtF140FinePerDay.Text = Format_Number(f140_141_data.GET_F140_FINE_PERDAY, , , True)
         txtPayLoc.Text = f140_141_data.GET_F140_PAY_AT
         txtF140AuthSection.Text = f140_141_data.GET_F140_AUTH_SECTION
         txtF140AuthTel.Text = f140_141_data.GET_F140_AUTH_TEL
         txtCreateUserF140.Text = f140_141_data.GET_F140_CREATE_USER
         txtCreateDatetimeF140.Text = ThaiDate(f140_141_data.GET_F140_CREATE_DATETIME)
         txtUpdateUserF140.Text = f140_141_data.GET_F140_UPDATE_USER
         txtUpdateDatetimeF140.Text = ThaiDate(f140_141_data.GET_F140_UPDATE_DATETIME)
         
      Case TYPE_UI.P141
         txtF141.Text = f140_141_data.GET_F141_NO
         mskF141Date.Text = ThaiDate(f140_141_data.GET_F141_DATE, , True)
         txtF141Subject.Text = f140_141_data.GET_F141_SUBJECT
         txtF141Inform.Text = f140_141_data.GET_F141_INFORM
         mskConsignDate.Text = ThaiDate(f140_141_data.GET_F141_CONSIGN_DATE, , True)
         txtF141FinePerDay.Text = Format_Number(f140_141_data.GET_F141_FINE_PERDAY, , , True)
         mskFineStartDate.Text = ThaiDate(f140_141_data.GET_F141_FINE_START_DATE, , True)
         mskFineEndDate.Text = ThaiDate(f140_141_data.GET_F141_FINE_END_DATE, , True)
         txtF141AuthSection.Text = f140_141_data.GET_F141_AUTH_SECTION
         txtF141AuthTel.Text = f140_141_data.GET_F141_AUTH_TEL
         txtCreateUserF141.Text = f140_141_data.GET_F141_CREATE_USER
         txtCreateDatetimeF141.Text = ThaiDate(f140_141_data.GET_F141_CREATE_DATETIME)
         txtUpdateUserF141.Text = f140_141_data.GET_F141_UPDATE_USER
         txtUpdateDatetimeF141.Text = ThaiDate(f140_141_data.GET_F141_UPDATE_DATETIME)
            
         Call SetUI(P141_AMT)
            
      Case TYPE_UI.P141_AMT
         txtTotFineDay.Text = Format_Number(f140_141_data.GET_F141_FINE_DAY, 0, , True)
         txtTotFineAmount.Text = Format_Number(f140_141_data.GET_F141_FINE_AMOUNT, , , True)
   End Select
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Function Validate(ByVal validateType As TAB_FORM) As Boolean
On Error GoTo ErrHandle
    
   Validate = False
   
   If Not optSupplierS.value And Not optSupplierC.value Then
      Call MsgBox(GetMsg(Missing_Data, "ประเภทผู้ขาย") _
                  , vbExclamation _
                  , MSG_TITLE_QUESTION)
      Call SetFocusControl(optSupplierS)
      GoTo BEFORE_EXIT
   End If
   
   Select Case validateType
      Case TAB_F140
         If Not AccValidate_Lengh(txtF140.Text, lblF140.Caption, 1, txtF140.maxLength, True, True) Then
            Call SetFocusControl(txtF140)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskF140Date.Text, "วันที่เอกสาร", True, True) Then
            Call SetFocusControl(mskF140Date)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_Compare(mskF140Date.Text, txtF1281Date.Text, _
                                          "วันที่เอกสาร", "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
            Call SetFocusControl(mskF140Date)
            GoTo BEFORE_EXIT
         End If
         
      Case TAB_F141
         If Not AccValidate_Lengh(txtF141.Text, lblF141.Caption, 1, txtF141.maxLength, True, True) Then
            Call SetFocusControl(txtF141)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskF141Date.Text, "วันที่เอกสาร", True, True) Then
            Call SetFocusControl(mskF141Date)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_Compare(mskF141Date.Text, txtF1281Date.Text, _
                                          "วันที่เอกสาร", "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
            Call SetFocusControl(mskF141Date)
            GoTo BEFORE_EXIT
         End If

         If Not AccValidate_Date(mskConsignDate.Text, lblConsignDate.Caption, True, True) Then
            Call SetFocusControl(mskConsignDate)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_Compare(mskConsignDate.Text, txtF1281Date.Text, _
                                          lblConsignDate.Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
            Call SetFocusControl(mskConsignDate)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskFineStartDate.Text, lblFineStartDate.Caption, True, True) Then
            Call SetFocusControl(mskFineStartDate)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskFineEndDate.Text, lblFineEndDate.Caption, True, True) Then
            Call SetFocusControl(mskFineEndDate)
            GoTo BEFORE_EXIT
         End If
         
'         If Not AccValidate_Date_Compare(mskFineStartDate.Text, txtF1281Date.Text, _
'                                         lblFineStartDate.Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
'            Call SetFocusControl(mskFineStartDate)
'            GoTo BEFORE_EXIT
'         End If
         
         If Not AccValidate_Date_Compare(mskFineEndDate.Text, txtF1281Date.Text, _
                                         lblFineEndDate.Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
            Call SetFocusControl(mskFineEndDate)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo(mskFineStartDate.Text, mskFineEndDate.Text, _
                                        lblFineStartDate.Caption, lblFineEndDate.Caption) Then
            Call SetFocusControl(mskFineStartDate)
            GoTo BEFORE_EXIT
         End If
   End Select
   
   Validate = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function GetFine(ByVal tabSelect As TAB_FORM) As Boolean
On Error GoTo ErrHandle
   
   GetFine = False
   
   If Not f140_141_service.GetFine(f140_141_data, tabSelect) Then GoTo BEFORE_EXIT
   
   GetFine = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFine")
   Err.Raise gErrhandler.LastErrNo, "GetFine", gErrhandler.LastErrMsg
End Function

Private Function DeleteF140() As Boolean
On Error GoTo ErrHandle
   
   DeleteF140 = False
   
   If Not f140_141_service.DelF140(f140_141_data) Then GoTo BEFORE_EXIT
   
   DeleteF140 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF140")
   Err.Raise gErrhandler.LastErrNo, "DeleteF140", gErrhandler.LastErrMsg
End Function

Private Function DeleteF141() As Boolean
On Error GoTo ErrHandle
   
   DeleteF141 = False
   
   If Not f140_141_service.DelF141(f140_141_data) Then GoTo BEFORE_EXIT
   
   DeleteF141 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF141")
   Err.Raise gErrhandler.LastErrNo, "DeleteF141", gErrhandler.LastErrMsg
End Function

Private Function SaveF140() As Boolean
On Error GoTo ErrHandle
   
   SaveF140 = False
   
   Select Case FormModeF140
      Case Enum_ScrMode.Add
         If Not f140_141_service.InsF140(f140_141_data) Then GoTo BEFORE_EXIT
         
      Case Enum_ScrMode.edit
         If Not f140_141_service.UpdF140(f140_141_data) Then GoTo BEFORE_EXIT
   End Select
   
   SaveF140 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveF140")
   Err.Raise gErrhandler.LastErrNo, "SaveF140", gErrhandler.LastErrMsg
End Function

Private Function SaveF141() As Boolean
On Error GoTo ErrHandle
   
   SaveF141 = False
   
   Select Case FormModeF141
      Case Enum_ScrMode.Add
         If Not f140_141_service.InsF141(f140_141_data) Then GoTo BEFORE_EXIT
         
      Case Enum_ScrMode.edit
         If Not f140_141_service.UpdF141(f140_141_data) Then GoTo BEFORE_EXIT
   End Select
         
   SaveF141 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveF141")
   Err.Raise gErrhandler.LastErrNo, "SaveF141", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Dim blnHaveF140 As Boolean
   Dim blnHaveF141 As Boolean
   
   If f140_141_data.GET_F140_ID <> "" Then
      blnHaveF140 = True
   End If
   If f140_141_data.GET_F141_ID <> "" Then
      blnHaveF141 = True
   End If
   
   mRemark = f140_141_data.GET_REMARK
   mFineAmt = IIf(blnHaveF141, f140_141_data.GET_F141_TOTAL_FINE_AMOUNT, "")
   mFineFlag = blnHaveF140 Or blnHaveF141

   Call Me.Hide
   
   RaiseEvent UnloadForm
   
   Set mLock = Nothing
   Set f140_141_service = Nothing
   Set f140_141_data = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub ExitForm()
On Error GoTo ErrHandle
   
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExitForm")
   Err.Raise gErrhandler.LastErrNo, "ExitForm", gErrhandler.LastErrMsg
End Sub
