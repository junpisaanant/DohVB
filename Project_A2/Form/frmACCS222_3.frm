VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS208_3 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "ค้นหาข้อมูลใบแจ้งเตือนการค้างชำระค่าเช่า"
   ClientHeight    =   4530
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4530
   ScaleWidth      =   11400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame 
      BackColor       =   &H80000018&
      Height          =   4515
      Index           =   4
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.Frame FrameUserType 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   885
         Index           =   1
         Left            =   8760
         TabIndex        =   1
         Top             =   3570
         Width           =   2535
         Begin EMS.SmartTextBox SmartTextBox3 
            Height          =   315
            Left            =   1950
            TabIndex        =   72
            Top             =   1080
            Width           =   3705
            _ExtentX        =   6535
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " สก.(งท.4)/445/2134"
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
         Begin VB.CommandButton cmd_User 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   5480
            TabIndex        =   3
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   2700
            TabIndex        =   2
            Top             =   360
            Width           =   375
         End
         Begin EMS.SmartTextBox txt_Payment 
            Height          =   315
            Index           =   1
            Left            =   1950
            TabIndex        =   4
            Top             =   1440
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "39,860.00"
            Alignment       =   1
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
         Begin EMS.SmartTextBox SmartTextBox2 
            Height          =   315
            Index           =   1
            Left            =   1950
            TabIndex        =   5
            Top             =   2160
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "39,860.00"
            Alignment       =   1
            ForeColor       =   16711680
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Index           =   1
            Left            =   1950
            TabIndex        =   6
            Top             =   1800
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "-"
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtDivision_Code 
            Height          =   315
            Index           =   1
            Left            =   1950
            TabIndex        =   7
            Top             =   360
            Width           =   700
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "647-00"
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Index           =   1
            Left            =   3120
            TabIndex        =   8
            Top             =   360
            Width           =   4005
            _ExtentX        =   7064
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " แขวงการทางหาฬสินธุ์"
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
         Begin EMS.SmartTextBox txt_User_Name 
            Height          =   315
            Index           =   1
            Left            =   1950
            TabIndex        =   9
            Top             =   720
            Width           =   3525
            _ExtentX        =   6218
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " นายคำพันธ์  บุญเพ็ง"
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
         Begin VB.Label Label2 
            BackColor       =   &H80000018&
            Caption         =   "เลขที่หนังสือรับสภาพหนี้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   160
            TabIndex        =   71
            Top             =   1140
            Width           =   1680
         End
         Begin VB.Label lbl_Total 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมทั้งสิ้น"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   1
            Left            =   1060
            TabIndex        =   17
            Top             =   2220
            Width           =   780
         End
         Begin VB.Label lbl_Tax 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ภาษีมูลค่าเพิ่ม"
            Height          =   195
            Index           =   1
            Left            =   865
            TabIndex        =   16
            Top             =   1860
            Width           =   975
         End
         Begin VB.Label lbl_Payment 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   6
            Left            =   625
            TabIndex        =   15
            Top             =   1500
            Width           =   1215
         End
         Begin VB.Label lbl_User 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   1195
            TabIndex        =   14
            Top             =   765
            Width           =   645
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงานผู้ชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   700
            TabIndex        =   13
            Top             =   405
            Width           =   1140
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   11
            Left            =   4080
            TabIndex        =   12
            Top             =   1500
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   15
            Left            =   4080
            TabIndex        =   11
            Top             =   2220
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   16
            Left            =   4080
            TabIndex        =   10
            Top             =   1860
            Width           =   285
         End
      End
      Begin VB.OptionButton opt1 
         BackColor       =   &H80000018&
         Caption         =   "ลูกหนี้ชำระครั้งเดียว"
         Height          =   255
         Left            =   1400
         TabIndex        =   61
         Top             =   200
         Width           =   1815
      End
      Begin VB.OptionButton opt2 
         BackColor       =   &H80000018&
         Caption         =   "ลูกหนี้สัญญาผ่อนชำระ"
         Height          =   255
         Left            =   3500
         TabIndex        =   60
         Top             =   200
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.Frame FrameUserType 
         BackColor       =   &H80000018&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3500
         Index           =   0
         Left            =   120
         TabIndex        =   32
         Top             =   500
         Width           =   7640
         Begin EMS.SmartTextBox SmartTextBox6 
            Height          =   315
            Left            =   5525
            TabIndex        =   76
            Top             =   960
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " ผช.445/755"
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
         Begin EMS.SmartTextBox SmartTextBox5 
            Height          =   315
            Left            =   1875
            TabIndex        =   74
            Top             =   960
            Width           =   1980
            _ExtentX        =   3493
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " สก.สพ.2/5/2550"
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
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   2020
            TabIndex        =   34
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton cmd_User 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   5640
            TabIndex        =   33
            Top             =   600
            Width           =   375
         End
         Begin EMS.SmartTextBox txtMoney5 
            Height          =   315
            Left            =   1305
            TabIndex        =   35
            Top             =   1680
            Width           =   700
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "70"
            Alignment       =   2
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
         Begin EMS.SmartTextBox SmartTextBox4 
            Height          =   315
            Left            =   1300
            TabIndex        =   36
            Top             =   1320
            Width           =   700
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "100"
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtTotal_Frame4 
            Height          =   315
            Index           =   0
            Left            =   4860
            TabIndex        =   37
            Top             =   3060
            Width           =   2010
            _ExtentX        =   3545
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "1,366.00 "
            Alignment       =   1
            ForeColor       =   16711680
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtTax_Frame4 
            Height          =   315
            Index           =   0
            Left            =   5910
            TabIndex        =   38
            Top             =   1320
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "1,366.00 "
            Alignment       =   1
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
         Begin GridEX20.GridEX grdFrame4 
            Height          =   900
            Left            =   200
            TabIndex        =   39
            Top             =   2100
            Width           =   7000
            _ExtentX        =   12356
            _ExtentY        =   1588
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            TabKeyBehavior  =   1
            ColumnAutoResize=   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            SelectionStyle  =   1
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ItemCount       =   1
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS208_3.frx":0000
            FormatStyle(2)  =   "frmACCS208_3.frx":015C
            FormatStyle(3)  =   "frmACCS208_3.frx":020C
            FormatStyle(4)  =   "frmACCS208_3.frx":02C0
            FormatStyle(5)  =   "frmACCS208_3.frx":0398
            FormatStyle(6)  =   "frmACCS208_3.frx":0450
            FormatStyle(7)  =   "frmACCS208_3.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS208_3.frx":0550
         End
         Begin EMS.SmartTextBox txtDivision_Code 
            Height          =   315
            Index           =   0
            Left            =   1300
            TabIndex        =   40
            Top             =   240
            Width           =   700
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "647-00"
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Index           =   0
            Left            =   2430
            TabIndex        =   41
            Top             =   240
            Width           =   5000
            _ExtentX        =   8811
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " แขวงการทางกาฬสินธุ์"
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
         Begin EMS.SmartTextBox txt_User_Name 
            Height          =   315
            Index           =   0
            Left            =   1305
            TabIndex        =   42
            Top             =   600
            Width           =   4275
            _ExtentX        =   7541
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   " นายคำพันธ์  บุญเพ็ง"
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
         Begin EMS.SmartTextBox txtMoney1 
            Height          =   315
            Left            =   3280
            TabIndex        =   43
            Top             =   1320
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   64
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "136,600.00 "
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtMoney2 
            Height          =   315
            Left            =   3280
            TabIndex        =   44
            Top             =   1680
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "95,620.00 "
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtMoney3 
            Height          =   315
            Left            =   5910
            TabIndex        =   45
            Top             =   1680
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "40,980.00 "
            Alignment       =   1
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
         Begin VB.Label Label4 
            BackColor       =   &H80000018&
            Caption         =   "เลขที่สัญญาผ่อนชำระ"
            Height          =   195
            Left            =   4000
            TabIndex        =   75
            Top             =   1020
            Width           =   1425
         End
         Begin VB.Label Label3 
            BackColor       =   &H80000018&
            Caption         =   "เลขที่หนังสือรับสภาพหนี้"
            Height          =   225
            Left            =   140
            TabIndex        =   73
            Top             =   1005
            Width           =   1660
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ลูกหนี้หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   140
            TabIndex        =   59
            Top             =   270
            Width           =   1110
         End
         Begin VB.Label lbl_User 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อลูกหนี้ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   590
            TabIndex        =   58
            Top             =   630
            Width           =   660
         End
         Begin VB.Label lblMoney1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "วงเงินที่ตั้งหนี้"
            Height          =   195
            Left            =   2260
            TabIndex        =   57
            Top             =   1380
            Width           =   945
         End
         Begin VB.Label ชำระแล้ว 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "เป็นเงิน"
            Height          =   195
            Left            =   2635
            TabIndex        =   56
            Top             =   1740
            Width           =   570
         End
         Begin VB.Label lblMoney3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "คงเหลือ"
            Height          =   195
            Left            =   5300
            TabIndex        =   55
            Top             =   1740
            Width           =   540
         End
         Begin VB.Label lblMoney4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนงวด"
            Height          =   195
            Left            =   485
            TabIndex        =   54
            Top             =   1380
            Width           =   765
         End
         Begin VB.Label lblMoney5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชำระแล้ว (งวด)"
            Height          =   195
            Left            =   200
            TabIndex        =   53
            Top             =   1740
            Width           =   1050
         End
         Begin VB.Label lblTax_Frame4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชำระ/งวด"
            Height          =   195
            Index           =   0
            Left            =   5150
            TabIndex        =   52
            Top             =   1380
            Width           =   690
         End
         Begin VB.Label lblTotal_Frame4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมทั้งสิ้น"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   0
            Left            =   3995
            TabIndex        =   51
            Top             =   3120
            Width           =   780
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   22
            Left            =   6940
            TabIndex        =   50
            Top             =   3120
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   24
            Left            =   7180
            TabIndex        =   49
            Top             =   1740
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   25
            Left            =   7180
            TabIndex        =   48
            Top             =   1380
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   26
            Left            =   4560
            TabIndex        =   47
            Top             =   1740
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   27
            Left            =   4540
            TabIndex        =   46
            Top             =   1380
            Width           =   285
         End
      End
      Begin VB.Frame Frame16 
         BackColor       =   &H80000018&
         Caption         =   "ชำระด้วย"
         Height          =   3500
         Left            =   7830
         TabIndex        =   18
         Top             =   500
         Width           =   3400
         Begin VB.ComboBox Combo1 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1395
            Style           =   2  'Dropdown List
            TabIndex        =   69
            Top             =   1680
            Width           =   1900
         End
         Begin VB.ComboBox cboChequeType 
            Height          =   315
            Left            =   1400
            Style           =   2  'Dropdown List
            TabIndex        =   66
            Top             =   1020
            Width           =   1900
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H80000018&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   160
            TabIndex        =   25
            Top             =   300
            Value           =   -1  'True
            Width           =   800
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H80000018&
            Caption         =   " เช็คธนาคาร"
            Height          =   255
            Left            =   160
            TabIndex        =   23
            Top             =   710
            Width           =   1190
         End
         Begin VB.ComboBox cboBank 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1400
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   1365
            Width           =   1900
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2520
            Style           =   1  'Graphical
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   2715
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAccountNo 
            Height          =   315
            Left            =   1395
            TabIndex        =   20
            Top             =   2370
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Left            =   1395
            TabIndex        =   21
            Top             =   2025
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtCash 
            Height          =   315
            Left            =   1400
            TabIndex        =   24
            Top             =   300
            Width           =   1445
            _ExtentX        =   2540
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "1,366.00 "
            Alignment       =   1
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1395
            TabIndex        =   26
            Top             =   2715
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtMoney 
            Height          =   315
            Left            =   1395
            TabIndex        =   65
            Top             =   3060
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Alignment       =   1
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
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   480
            TabIndex        =   70
            Top             =   1740
            Width           =   870
         End
         Begin VB.Label lblBank 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   510
            TabIndex        =   68
            Top             =   1425
            Width           =   840
         End
         Begin VB.Label lblChequeType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   510
            TabIndex        =   67
            Top             =   1080
            Width           =   840
         End
         Begin VB.Label Label21 
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Left            =   2900
            TabIndex        =   31
            Top             =   360
            Width           =   360
         End
         Begin VB.Label Label22 
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Left            =   990
            TabIndex        =   30
            Top             =   2085
            Width           =   360
         End
         Begin VB.Label Label23 
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่"
            Height          =   195
            Left            =   975
            TabIndex        =   29
            Top             =   2430
            Width           =   375
         End
         Begin VB.Label Label24 
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   840
            TabIndex        =   28
            Top             =   2775
            Width           =   495
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFC0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Left            =   540
            TabIndex        =   27
            Top             =   3120
            Width           =   795
         End
      End
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   1320
         TabIndex        =   62
         Top             =   4080
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "  นายคำพันธ์  บุญเพ็ง"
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
      Begin VB.Label lblReceipt 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   4
         Left            =   225
         TabIndex        =   64
         Top             =   4140
         Width           =   930
      End
      Begin VB.Label lblUserType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทลูกหนี้"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   180
         TabIndex        =   63
         Top             =   230
         Width           =   975
      End
   End
End
Attribute VB_Name = "frmACCS208_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmACCS208_2"
Private mLock As clsLockUI
Private mCArray As CgrdArray, mcArray_Frame4 As CgrdArray
Private mCGridEx As CGridEX, mcGridEX_Frame4 As CGridEX

Private Sub cmd_User_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmACCS244
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS244
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd_User_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDivision_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmACCS252
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS252
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDivision_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub Form_Load()
    Set mLock = New clsLockUI
    Call mLock.Init(Me)
    
    cmdDate.Picture = LoadResPicture("CALENDAR", 0)
'    mskDate.Text = "06/08/2553"
    
    cboBank.AddItem ("กรุงไทย")
    cboBank.AddItem ("กสิกรไทย")
    cboBank.AddItem ("ไทยพาณิชย์")
    cboBank.AddItem ("กรุงเทพ")
    
    cboChequeType.AddItem ("เช็คที่สั่งจ่ายกรมฯ")
    cboChequeType.AddItem ("เช็คที่ไม่ได้สั่งจ่ายกรมฯ")
    cboChequeType.AddItem ("เช็คเงินโอน")
    cboChequeType.ListIndex = 0
    
    FrameUserType(0).Visible = True
    FrameUserType(0).Left = 120
    FrameUserType(0).Top = 500
    FrameUserType(0).Width = 7640
    FrameUserType(0).Height = 3500
    
    FrameUserType(1).Visible = False
    FrameUserType(1).Left = 120
    FrameUserType(1).Top = 500
    FrameUserType(1).Width = 7640
    FrameUserType(1).Height = 3500
    
   optCash.Value = True
   optCheqe.Value = False
   txtCash.Enabled = False
   txtCash.Text = "1,360.00 "
   cboBank.Enabled = False
   txtBranch.Enabled = False
   txtBranch.Text = ""
   txtAccountNo.Enabled = False
   txtAccountNo.Text = ""
   mskDate.Enabled = False
   mskDate.Text = "__/__/____"
   txtMoney.Enabled = False
   txtMoney.Text = ""
   
   txtReceipt.Text = " นายคำพันธ์  บุญเพ็ง"

    Call InitGrid
End Sub

Private Sub opt1_Click()
   FrameUserType(0).Visible = False
   FrameUserType(1).Visible = True
   
   optCash.Value = False
   optCheqe.Value = True
   txtCash.Enabled = False
   txtCash.Text = ""
   cboBank.Enabled = True
   cboBank.Text = "กรุงไทย"
   txtBranch.Enabled = True
   txtBranch.Text = "กาฬสินธุ์"
   txtAccountNo.Enabled = True
   txtAccountNo.Text = "246800"
   mskDate.Enabled = True
   mskDate.Text = "02/07/2553"
   txtMoney.Enabled = True
   optCash.Value = False
   optCheqe.Value = True
   txtMoney.Text = "39,860.00"
   
   txtReceipt.Text = " นายคำพันธ์  บุญเพ็ง"

End Sub

Private Sub opt2_Click()
   FrameUserType(0).Visible = True
   FrameUserType(1).Visible = False
   
   optCash.Value = True
   optCheqe.Value = False
   txtCash.Enabled = False
   txtCash.Text = "1,360.00 "
   cboBank.Enabled = False
   cboBank.ListIndex = -1
   txtBranch.Enabled = False
   txtBranch.Text = ""
   txtAccountNo.Enabled = False
   txtAccountNo.Text = ""
   mskDate.Enabled = False
   mskDate.Text = "__/__/____"
   txtMoney.Enabled = False
   txtMoney.Text = ""
   
   txtReceipt.Text = " นายคำพันธ์  บุญเพ็ง"
End Sub

Private Sub InitGrid()

Dim m_ColCount As Long, m_ColCount_Frame4 As Long
Dim m_GXColumns() As GXColumn, m_GXColumns_Frame4() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEx = New CGridEX
Set mcGridEX_Frame4 = New CGridEX
Set mCArray = New CgrdArray
Set mcArray_Frame4 = New CgrdArray

   Call Grid_Init_Default(grdFrame4, False, True, True)

   Call AddGridColumn(m_GXColumns_Frame4, m_ColCount_Frame4, jgexCheckBox, jgexEditNone, "", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Frame4, m_ColCount_Frame4, jgexText, jgexEditNone, "งวดที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Frame4, m_ColCount_Frame4, jgexText, jgexEditNone, "เดือน / ปี", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Frame4, m_ColCount_Frame4, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)
   
   m_TotalWidth = 18

   Call CrateGrid(grdFrame4, m_GXColumns_Frame4, m_TotalWidth, 300)
   
      
   grdFrame4.Columns(1).Width = 750
   grdFrame4.Columns(2).Width = 1230
   grdFrame4.Columns(3).Width = 2400
   grdFrame4.Columns(4).Width = 2010
   
   Call mcArray_Frame4.Init(4)
   Call AddData
   Call mcGridEX_Frame4.InitObject(grdFrame4, mcArray_Frame4, , False)

   mcGridEX_Frame4.AutoSortColumn = False
   mcGridEX_Frame4.NotColumnResize = True

End Sub

Private Sub AddData()
    Dim Data_Frame4(4) As String
    
    Data_Frame4(0) = ""
    Data_Frame4(1) = "71"
    Data_Frame4(2) = "มกราคม 53"
    Data_Frame4(3) = "1,366.00 "
    mcArray_Frame4.Add (Data_Frame4)

    Data_Frame4(0) = ""
    Data_Frame4(1) = "72"
    Data_Frame4(2) = "กุมภาพันธ์ 53"
    Data_Frame4(3) = "1,366.00 "
    mcArray_Frame4.Add (Data_Frame4)

    Data_Frame4(0) = ""
    Data_Frame4(1) = "73"
    Data_Frame4(2) = "มีนาคม 53"
    Data_Frame4(3) = "1,366.00 "
    mcArray_Frame4.Add (Data_Frame4)
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
