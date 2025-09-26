VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS204 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7320
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11790
   LinkTopic       =   "Form1"
   ScaleHeight     =   7320
   ScaleWidth      =   11790
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4890
      TabIndex        =   114
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "ตัวอย่างไฟล์"
      Height          =   375
      Left            =   7350
      TabIndex        =   113
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "นำเข้าไฟล์"
      Height          =   375
      Left            =   6120
      TabIndex        =   112
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3660
      TabIndex        =   40
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10530
      TabIndex        =   42
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9300
      TabIndex        =   41
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2430
      TabIndex        =   39
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1230
      TabIndex        =   38
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   37
      Top             =   6720
      Width           =   1185
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10530
      TabIndex        =   43
      Top             =   6720
      Width           =   1185
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   45
      Top             =   -90
      Width           =   11715
      Begin VB.CommandButton cmdShowData 
         Caption         =   "แสดงข้อมูล"
         Height          =   375
         Left            =   8550
         TabIndex        =   4
         Top             =   180
         Width           =   1485
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3405
         Index           =   0
         Left            =   90
         TabIndex        =   46
         Top             =   3210
         Width           =   11580
         Begin VB.Frame Frame1 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Height          =   255
            Left            =   1710
            TabIndex        =   111
            Top             =   690
            Width           =   2325
            Begin VB.OptionButton optUse 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ไม่พร้อมใช้"
               Height          =   195
               Index           =   1
               Left            =   900
               TabIndex        =   12
               Top             =   0
               Width           =   1095
            End
            Begin VB.OptionButton optUse 
               BackColor       =   &H00E8EFE0&
               Caption         =   "พร้อมใช้"
               Height          =   195
               Index           =   0
               Left            =   0
               TabIndex        =   11
               Top             =   0
               Value           =   -1  'True
               Width           =   915
            End
         End
         Begin VB.CheckBox chkReport 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ไม่มีการรายงาน"
            Height          =   345
            Left            =   180
            TabIndex        =   10
            Top             =   600
            Width           =   1455
         End
         Begin VB.ComboBox cboReason 
            Height          =   315
            Left            =   4680
            TabIndex        =   13
            Text            =   "cboReason"
            Top             =   630
            Width           =   2295
         End
         Begin VB.CommandButton cmdUpdateMeter 
            Caption         =   "แก้ไขมิเตอร์"
            Height          =   285
            Left            =   9870
            TabIndex        =   84
            Top             =   150
            Width           =   1545
         End
         Begin VB.CommandButton cmdSavePeriod 
            Caption         =   "บันทึกช่วงเข้าซ่อม"
            Height          =   285
            Left            =   9870
            TabIndex        =   83
            Top             =   465
            Width           =   1545
         End
         Begin EMS.ComboSelect cboEmp_name 
            Height          =   315
            Left            =   4680
            TabIndex        =   8
            Top             =   210
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.CheckBox chkoil 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เติมน้ำมันเชื้อเพลิง"
            Height          =   315
            Left            =   8160
            TabIndex        =   30
            Top             =   1230
            Width           =   1695
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Caption         =   "ข้อมูลผู้ใช้"
            Height          =   330
            Left            =   120
            TabIndex        =   71
            Top             =   3015
            Width           =   11295
            Begin EMS.SmartTextBox txtCreateUser 
               Height          =   315
               Left            =   600
               TabIndex        =   72
               TabStop         =   0   'False
               Top             =   15
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   556
               BackColor       =   14737632
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txtCreateDate 
               Height          =   315
               Left            =   3420
               TabIndex        =   73
               TabStop         =   0   'False
               Top             =   15
               Width           =   1815
               _ExtentX        =   3201
               _ExtentY        =   556
               Alignment       =   2
               BackColor       =   14737632
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txtUpdateUser 
               Height          =   315
               Left            =   6120
               TabIndex        =   74
               TabStop         =   0   'False
               Top             =   15
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   556
               BackColor       =   14737632
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txtUpdateDate 
               Height          =   315
               Left            =   9240
               TabIndex        =   75
               TabStop         =   0   'False
               Top             =   15
               Width           =   1815
               _ExtentX        =   3201
               _ExtentY        =   556
               Alignment       =   2
               BackColor       =   14737632
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้สร้าง"
               Height          =   255
               Index           =   0
               Left            =   60
               TabIndex        =   79
               Top             =   60
               Width           =   555
            End
            Begin VB.Label Label4 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สร้าง"
               Height          =   255
               Left            =   2760
               TabIndex        =   78
               Top             =   60
               Width           =   855
            End
            Begin VB.Label Label5 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ปรับปรุง"
               Height          =   255
               Left            =   8280
               TabIndex        =   77
               Top             =   60
               Width           =   915
            End
            Begin VB.Label Label6 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ปรับปรุง"
               Height          =   255
               Left            =   5400
               TabIndex        =   76
               Top             =   60
               Width           =   735
            End
         End
         Begin VB.OptionButton optMeter 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ใช้งานได้"
            Height          =   195
            Index           =   0
            Left            =   5250
            TabIndex        =   16
            Top             =   1125
            Width           =   1035
         End
         Begin VB.OptionButton optMeter 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ชำรุด/ไม่มีมิเตอร์"
            Height          =   195
            Index           =   1
            Left            =   6300
            TabIndex        =   17
            Top             =   1125
            Width           =   1575
         End
         Begin VB.Frame fraoil 
            BackColor       =   &H00E8EFE0&
            Caption         =   "น้ำมันเชื้อเพลิงที่เติม/ลิตร"
            ForeColor       =   &H00000000&
            Height          =   1425
            Left            =   8160
            TabIndex        =   64
            Top             =   1545
            Width           =   3135
            Begin VB.OptionButton opt3 
               BackColor       =   &H00E8EFE0&
               Caption         =   "อื่นๆ"
               Height          =   195
               Left            =   1890
               TabIndex        =   33
               Top             =   285
               Width           =   675
            End
            Begin VB.OptionButton opt2 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ดีเซล"
               Height          =   195
               Left            =   1110
               TabIndex        =   32
               Top             =   285
               Value           =   -1  'True
               Width           =   675
            End
            Begin VB.OptionButton opt1 
               BackColor       =   &H00E8EFE0&
               Caption         =   "เบนซิน"
               Height          =   195
               Left            =   90
               TabIndex        =   31
               Top             =   285
               Width           =   855
            End
            Begin EMS.SmartTextBox txtOld_amount 
               Height          =   315
               Left            =   960
               TabIndex        =   35
               Top             =   960
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   6
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txtOld_name 
               Height          =   315
               Left            =   960
               TabIndex        =   34
               Top             =   600
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin VB.Label Label32 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนลิตร"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   66
               Top             =   960
               Width           =   855
            End
            Begin VB.Label lblType_oil 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ชนิด"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   540
               TabIndex        =   65
               Top             =   600
               Width           =   375
            End
         End
         Begin VB.Frame Frame9 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ชั่วโมงที่ไม่ปฏิบัติงาน"
            ForeColor       =   &H00000000&
            Height          =   1035
            Left            =   4440
            TabIndex        =   60
            Top             =   1545
            Width           =   3615
            Begin EMS.SmartTextBox txt_F 
               Height          =   315
               Left            =   360
               TabIndex        =   24
               ToolTipText     =   "อุปสรรคธรรมชาติ"
               Top             =   270
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txt_R 
               Height          =   315
               Left            =   360
               TabIndex        =   25
               ToolTipText     =   "ชำรุด/บริการหล่อลื่น"
               Top             =   630
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txt_S 
               Height          =   315
               Left            =   1410
               TabIndex        =   27
               ToolTipText     =   "รองานระหว่างเช่า"
               Top             =   630
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txt_N 
               Height          =   315
               Left            =   1410
               TabIndex        =   26
               ToolTipText     =   "รอสนับสนุนงาน"
               Top             =   270
               Width           =   690
               _ExtentX        =   1217
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txt_U 
               Height          =   315
               Left            =   2535
               TabIndex        =   28
               ToolTipText     =   "ความผิดของผู้ให้เช่า"
               Top             =   270
               Width           =   690
               _ExtentX        =   1217
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txt_Y 
               Height          =   315
               Left            =   2535
               TabIndex        =   29
               TabStop         =   0   'False
               ToolTipText     =   "รอการเช่า"
               Top             =   630
               Width           =   690
               _ExtentX        =   1217
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "N"
               Height          =   195
               Left            =   1230
               TabIndex        =   87
               ToolTipText     =   "รอสนับสนุนงาน"
               Top             =   285
               Width           =   120
            End
            Begin VB.Label Label35 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "U"
               Height          =   195
               Left            =   2310
               TabIndex        =   86
               ToolTipText     =   "ความผิดของผู้ให้เช่า"
               Top             =   285
               Width           =   120
            End
            Begin VB.Label Label30 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "S"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1230
               TabIndex        =   63
               ToolTipText     =   "รองานระหว่างเช่า"
               Top             =   645
               Width           =   135
            End
            Begin VB.Label Label29 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "R"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   180
               TabIndex        =   62
               ToolTipText     =   "ชำรุด/บริการหล่อลื่น"
               Top             =   645
               Width           =   135
            End
            Begin VB.Label Label17 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "F"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   180
               TabIndex        =   61
               ToolTipText     =   "อุปสรรคธรรมชาติ"
               Top             =   285
               Width           =   255
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "Y"
               Height          =   195
               Left            =   2310
               TabIndex        =   120
               ToolTipText     =   "รอเช่าใช้"
               Top             =   645
               Width           =   105
            End
         End
         Begin VB.Frame Frame8 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ชั่วโมงที่ปฏิบัติงาน"
            ForeColor       =   &H00000000&
            Height          =   1035
            Left            =   60
            TabIndex        =   55
            Top             =   1545
            Width           =   2235
            Begin EMS.SmartTextBox txt_W 
               Height          =   315
               Left            =   360
               TabIndex        =   19
               ToolTipText     =   "งานตามหน้าที่ปกติ"
               Top             =   270
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txt_M 
               Height          =   315
               Left            =   360
               TabIndex        =   20
               ToolTipText     =   "งานของผู้ให้เช่า"
               Top             =   630
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txt_V 
               Height          =   315
               Left            =   1380
               TabIndex        =   22
               ToolTipText     =   "งานอื่นๆของกรมฯ"
               Top             =   630
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin EMS.SmartTextBox txt_C 
               Height          =   315
               Left            =   1380
               TabIndex        =   21
               ToolTipText     =   "งานฉุกเฉิน/สาธารณะ"
               Top             =   270
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin VB.Label Label28 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "C"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1200
               TabIndex        =   59
               ToolTipText     =   "งานฉุกเฉิน/สาธารณะ"
               Top             =   285
               Width           =   255
            End
            Begin VB.Label Label27 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "V"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1200
               TabIndex        =   58
               ToolTipText     =   "งานอื่นๆของกรมฯ"
               Top             =   645
               Width           =   135
            End
            Begin VB.Label Label26 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "M"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   57
               ToolTipText     =   "งานของผู้ให้เช่า"
               Top             =   645
               Width           =   255
            End
            Begin VB.Label Label25 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "W"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   56
               ToolTipText     =   "งานตามหน้าที่ปกติ"
               Top             =   285
               Width           =   255
            End
         End
         Begin VB.Frame Frame7 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ชั่วโมงที่ปฏิบัติงานอื่น ๆ"
            ForeColor       =   &H00000000&
            Height          =   1035
            Left            =   2370
            TabIndex        =   53
            Top             =   1545
            Width           =   1995
            Begin EMS.SmartTextBox txt_O 
               Height          =   315
               Left            =   270
               TabIndex        =   23
               ToolTipText     =   "งานนอกกรมฯ"
               Top             =   360
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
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
            Begin VB.Label Label23 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "O"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   54
               ToolTipText     =   "งานนอกกรมฯ"
               Top             =   375
               Width           =   255
            End
         End
         Begin VB.CheckBox ChkHoliday 
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันหยุด"
            Height          =   315
            Left            =   2100
            TabIndex        =   7
            Top             =   180
            Width           =   855
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   1680
            Style           =   1  'Graphical
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin EMS.SmartTextBox txtRoad_no 
            Height          =   315
            Left            =   1320
            TabIndex        =   14
            Top             =   1080
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtKilometer 
            Height          =   315
            Left            =   3120
            TabIndex        =   15
            Top             =   1080
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   10
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtMeter_EOD 
            Height          =   435
            Left            =   9060
            TabIndex        =   18
            Top             =   780
            Width           =   2355
            _ExtentX        =   4154
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   7
            MaxValue        =   0
            MaxLength       =   9
            MultiLine       =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   4210816
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   14.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   840
            TabIndex        =   36
            Top             =   2640
            Width           =   4665
            _ExtentX        =   8229
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
            Left            =   465
            TabIndex        =   6
            Top             =   180
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtCal_Hour 
            Height          =   315
            Left            =   6840
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   2640
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtEmpPos 
            Height          =   315
            Left            =   7710
            TabIndex        =   9
            Top             =   210
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   -1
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
         Begin VB.Label Label40 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "สาเหตุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4140
            TabIndex        =   85
            Top             =   630
            Width           =   495
         End
         Begin VB.Label Label39 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7050
            TabIndex        =   82
            Top             =   225
            Width           =   600
         End
         Begin VB.Label Label10 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชั่วโมงทั้งหมด"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5820
            TabIndex        =   70
            Top             =   2655
            Width           =   975
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "พนักงานขับรถ/ควบคุม"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3000
            TabIndex        =   68
            Top             =   225
            Width           =   1635
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "สภาพมิเตอร์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4305
            TabIndex        =   67
            Top             =   1125
            Width           =   855
         End
         Begin VB.Label Label22 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   52
            Top             =   2655
            Width           =   735
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "มิเตอร์เลิกงาน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7980
            TabIndex        =   51
            Top             =   945
            Width           =   1035
         End
         Begin VB.Label Label50 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "กิโลเมตร"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2370
            TabIndex        =   50
            Top             =   1125
            Width           =   735
         End
         Begin VB.Label Label9 
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเลขสายทาง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   120
            TabIndex        =   48
            Top             =   1125
            Width           =   1155
         End
         Begin VB.Label Label7 
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   120
            TabIndex        =   47
            Top             =   225
            Width           =   315
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3315
         Index           =   1
         Left            =   720
         TabIndex        =   88
         Top             =   3240
         Width           =   11775
         Begin EMS.SmartTextBox txtDocDate 
            Height          =   315
            Left            =   2610
            TabIndex        =   106
            TabStop         =   0   'False
            Top             =   390
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin VB.CommandButton cmdUse 
            Caption         =   "รายละเอียดการขอใช้"
            Height          =   285
            Left            =   9585
            TabIndex        =   90
            Top             =   630
            Width           =   1725
         End
         Begin VB.CommandButton cmdConDetail 
            Caption         =   "รายละเอียดสัญญาเช่า"
            Height          =   285
            Left            =   9585
            TabIndex        =   89
            Top             =   315
            Width           =   1725
         End
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Left            =   3465
            TabIndex        =   91
            TabStop         =   0   'False
            Top             =   2385
            Width           =   3300
            _ExtentX        =   5821
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtRentOrgCode 
            Height          =   315
            Left            =   2610
            TabIndex        =   92
            TabStop         =   0   'False
            Top             =   2385
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtOwnOrgName 
            Height          =   315
            Left            =   3465
            TabIndex        =   93
            TabStop         =   0   'False
            Top             =   2025
            Width           =   3300
            _ExtentX        =   5821
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtOwnOrgCode 
            Height          =   315
            Left            =   2610
            TabIndex        =   94
            TabStop         =   0   'False
            Top             =   2025
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtEQSetTypeName 
            Height          =   315
            Left            =   3465
            TabIndex        =   95
            TabStop         =   0   'False
            Top             =   1485
            Width           =   3300
            _ExtentX        =   5821
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtUseDocNo 
            Height          =   315
            Left            =   2610
            TabIndex        =   96
            TabStop         =   0   'False
            Top             =   1125
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtRentDocNo 
            Height          =   315
            Left            =   2610
            TabIndex        =   97
            TabStop         =   0   'False
            Top             =   750
            Width           =   2400
            _ExtentX        =   4233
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
            Id              =   ""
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
         Begin EMS.SmartTextBox txtUseDocDate 
            Height          =   315
            Left            =   5625
            TabIndex        =   107
            TabStop         =   0   'False
            Top             =   1125
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtRentDocDate 
            Height          =   315
            Left            =   5625
            TabIndex        =   108
            TabStop         =   0   'False
            Top             =   750
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtEQSetTypeCode 
            Height          =   315
            Left            =   2610
            TabIndex        =   110
            TabStop         =   0   'False
            Top             =   1485
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin VB.Label Label41 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะเครื่องจักรกล ณ วันที่"
            Height          =   195
            Left            =   630
            TabIndex        =   105
            Top             =   450
            Width           =   1920
         End
         Begin VB.Label Label36 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลผู้ให้เช่า"
            Height          =   195
            Left            =   735
            TabIndex        =   104
            Top             =   2400
            Width           =   1815
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
            Height          =   195
            Left            =   690
            TabIndex        =   103
            Top             =   2040
            Width           =   1860
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชุดเครื่องจักรกล"
            Height          =   195
            Left            =   1425
            TabIndex        =   102
            Top             =   1500
            Width           =   1125
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ขออนุญาตใช้เครื่องจักรกล"
            Height          =   195
            Left            =   375
            TabIndex        =   101
            Top             =   1140
            Width           =   2175
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   5085
            TabIndex        =   100
            Top             =   1170
            Width           =   480
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   5085
            TabIndex        =   99
            Top             =   810
            Width           =   480
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่สัญญาเช่าเครื่องจักรกล"
            Height          =   195
            Left            =   585
            TabIndex        =   98
            Top             =   780
            Width           =   1965
         End
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   6885
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   210
         Width           =   1410
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   2355
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   4154
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   14
         Column(1)       =   "frmEMSS204.frx":0000
         Column(2)       =   "frmEMSS204.frx":0148
         Column(3)       =   "frmEMSS204.frx":02A0
         Column(4)       =   "frmEMSS204.frx":03C0
         Column(5)       =   "frmEMSS204.frx":04D8
         Column(6)       =   "frmEMSS204.frx":05E0
         Column(7)       =   "frmEMSS204.frx":06E8
         Column(8)       =   "frmEMSS204.frx":07F0
         Column(9)       =   "frmEMSS204.frx":08F8
         Column(10)      =   "frmEMSS204.frx":0A00
         Column(11)      =   "frmEMSS204.frx":0B0C
         Column(12)      =   "frmEMSS204.frx":0C18
         Column(13)      =   "frmEMSS204.frx":0D24
         Column(14)      =   "frmEMSS204.frx":0E4C
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS204.frx":0F68
         FormatStyle(2)  =   "frmEMSS204.frx":1048
         FormatStyle(3)  =   "frmEMSS204.frx":11A4
         FormatStyle(4)  =   "frmEMSS204.frx":1254
         FormatStyle(5)  =   "frmEMSS204.frx":1308
         FormatStyle(6)  =   "frmEMSS204.frx":13E0
         FormatStyle(7)  =   "frmEMSS204.frx":1498
         ImageCount      =   0
         PrinterProperties=   "frmEMSS204.frx":14B8
      End
      Begin VB.CommandButton cmdDoh_id 
         Caption         =   "..."
         Height          =   300
         Left            =   4920
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   225
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDoh_no 
         Height          =   300
         Left            =   3540
         TabIndex        =   0
         Top             =   225
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   5535
         TabIndex        =   2
         Top             =   210
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   2642
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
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
      Begin EMS_Control.SmartTab stbTab 
         Height          =   450
         Left            =   120
         TabIndex        =   109
         Top             =   2970
         Width           =   3510
         _ExtentX        =   6191
         _ExtentY        =   794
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
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackColor       =   &H000000FF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5400
         TabIndex        =   81
         Top             =   240
         Width           =   105
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackColor       =   &H000000FF&
         BackStyle       =   0  'Transparent
         Caption         =   "เดือน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6435
         TabIndex        =   80
         Top             =   240
         Width           =   390
      End
      Begin VB.Label Label11 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1830
         TabIndex        =   49
         Top             =   210
         Width           =   1635
      End
   End
   Begin MSComDlg.CommonDialog importFromCsv 
      Left            =   8670
      Top             =   6750
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin EMS.SmartTextBox txtCause 
      Height          =   315
      Left            =   240
      TabIndex        =   115
      Top             =   30
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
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
   Begin EMS.SmartTextBox txtOther_Org_Code 
      Height          =   315
      Left            =   630
      TabIndex        =   117
      Top             =   240
      Visible         =   0   'False
      Width           =   1785
      _ExtentX        =   3149
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   5
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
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
   Begin VB.Label Label24 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "รหัสศูนย์เครื่องจักรกลที่ปฏิบัติงาน"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   0
      TabIndex        =   119
      Top             =   0
      Visible         =   0   'False
      Width           =   2355
   End
   Begin VB.Label Label37 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFF0E1&
      BackStyle       =   0  'Transparent
      Caption         =   "อื่นๆ (O)"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   0
      TabIndex        =   118
      Top             =   270
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.Label Label20 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "สาเหตุอื่น ๆ ที่ไม่ปฏิบัติงาน"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   0
      TabIndex        =   116
      Top             =   0
      Visible         =   0   'False
      Width           =   2085
   End
End
Attribute VB_Name = "frmEMSS204"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS204"
Private Const SCREEN_ID = "EMSS204"
Private mSCREEN_NO As String
Private Const TITLE_NAME = "บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ"
Private msForm As String
Private iMode As Enum_ScrMode
Private mORG_ID As String
Private Org_Center As String
Private mFlag_Con As String

Private mDOH_ID As String
Private mEQ_TYPE_NAME As String
Private mSP_ID As String
Private mEN_TYPE_CODE As String
Private mRentGroupName As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mDATE_OLD As String

Private Const Check_True As String = 1
Private Const Check_False As String = 0


Private Const Flag_Conname_Y As String = "มีสัญญาเช่า/ใช้"
Private Const Flag_Conname_N As String = "ไม่มีสัญญาเช่า/ใช้"

Private Const Type_Benzine As Long = 1
Private Const Type_Diesel As Long = 2
Private Const Type_Other As Long = 3
Private Enum COL_IMPORT
   ORG_CODE
   DOH_NO
   DOC_DAY
   DOC_MONTH
   DOC_YEAR
   FLAG_HOLIDAY
   DRIVER_NAME
   DRIVER_POS
   METER_STATUS
   METER_END_OF_DAY
   WORK_W
   WORK_M
   WORK_C
   WORK_V
   WORK_O
   WORK_F
   WORK_R
   WORK_S
   WORK_N
   WORK_U
   OIL_TYPE
   OIL_NAME
   OIL_AMOUNT
   Remark
   DOC_DATE
   count
End Enum

Private Enum COL
   DOC_DATE = 0
   FLAG_HOLIDAY
   ROAD_NO
   ROAD_KM
   WORK_W
   WORK_M
   WORK_C
   WORK_V
   WORK_O
   WORK_F
   WORK_R
   WORK_S
   WORK_N
   WORK_U
   WORK_Y
   METER_END_OF_DAY
   OWN_ORG_NAME
   RENT_CON_ORG_NAME
   FLAG_RENT_CON
   RENT_DOC_NO
   INSTAL_NO
   USE_DOC_NO
   FLAG_REPORT_DESC
   FLAG_READY_USE_DESC
   cause
   EDIT_FLAG
   
   FLAG_REPORT
   FLAG_READY_USE
   TRANS_TO_ORG_ID
   Remark
   METER_STATUS
   OIL_TYPE
   OIL_NAME
   OIL_AMOUNT
   OTHER_ORG_CODE
   Create_User
   CREATE_DATETIME
   Update_User
   UPDATE_DATETIME
   ORG_ID
   ORG_CODE
   ORG_NAME
   OWN_ORG_ID
   OWN_ORG_CODE
   RENT_CON_ORG_ID
   RENT_CON_ORG_CODE
   FLAG_WORK
   MIN_HOUR
   MAX_HOUR
   DRIVER_NAME
   DRIVER_POS
   NOT_READY_CAUSE
   REPL_DOH_ID
   RENT_ID
   RENT_TYPE
   EQ_SET_TYPE_CODE
   EQ_SET_TYPE_NAME
   RENT_DOC_DATE
   USE_DOC_DATE
   COL_COUNT
End Enum

Private Sub cboEmp_name_Change()
On Error GoTo ErrHandle
   txtEmpPos.Text = cboEmp_name.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEmp_name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEmp_name_Click()
On Error GoTo ErrHandle
   txtEmpPos.Text = cboEmp_name.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEmp_name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Change()
On Error GoTo ErrHandle

   If iMode = Ready Then
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call ClearField_NonClear_MskDoh_no
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Ready Then
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call ClearField_NonClear_MskDoh_no
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub chkoil_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Call CheckOilChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkoil_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckOilChange()
On Error GoTo ErrHandle

   Select Case chkoil.value
      Case Check_False
         fraoil.Visible = False
'         lblType_oil.Visible = False
         Label32.Visible = False
         txtOld_amount.Visible = False
         txtOld_name.Text = ""
         txtOld_amount.Text = ""
      Case Check_True
         fraoil.Visible = True
         mLock.UnlockUI
         Label32.Visible = True
         txtOld_amount.Visible = True
         Call stbTab.Click_Tab(0)
         mLock.UnlockUI: If txtOld_amount.Enabled Then Call stbTab.Click_Tab(0): txtOld_amount.SetFocus
         
         Select Case mEN_TYPE_CODE
            Case Type_Benzine
               opt1.value = True
               lblType_oil.Visible = False
               txtOld_name.Visible = False
               txtOld_name.Text = ""
            Case Type_Diesel
               opt2.value = True
               lblType_oil.Visible = False
               txtOld_name.Visible = False
               txtOld_name.Text = ""
            Case Else
               opt3.value = True
               lblType_oil.Visible = True
               txtOld_name.Visible = True
               txtOld_name.Text = ""
               Call stbTab.Click_Tab(0): txtOld_name.SetFocus
         End Select
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckOilChange")
   Err.Raise gErrhandler.LastErrNo, "CheckOilChange", gErrhandler.LastErrMsg
End Sub

Private Sub chkReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If val(chkReport.value) <> 0 Then
'      optUse(0).Enabled = True
'      optUse(1).Enabled = True
'      optUse(0).value = True
      NoReport (True)
      Call CheckOilChange
      txt_C.Text = "0"
      txt_F.Text = "0"
      txt_M.Text = "0"
      txt_N.Text = "0"
      txt_W.Text = "0"
      txt_O.Text = "0"
      txt_V.Text = "0"
      txt_U.Text = "0"
      txt_R.Text = "0"
      txt_S.Text = "0"
      txt_Y.Text = "0"
      txtKilometer.Text = ""
      txtRoad_no.Text = ""
   Else
'      optUse(0).Enabled = False
'      optUse(1).Enabled = False
'      optUse(0).value = False
'      optUse(1).value = False
'      cboReason.Enabled = False
'      cboReason.Text = ""
      NoReport (False)
   End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function NoReport(val As Boolean)
On Error GoTo ErrHandle
   
   txtRoad_no.Locked = val
   txtKilometer.Locked = val
   txt_W.Locked = val
   txt_M.Locked = val
   txt_C.Locked = val
   txt_V.Locked = val
   txt_O.Locked = val
   txtOther_Org_Code.Locked = val
   txt_F.Locked = val
   txt_N.Locked = False
   txt_R.Locked = False
   txt_U.Locked = val
   txt_S.Locked = val
   txtCause.Locked = val
   txtRemark.Locked = val
   If val Then
      chkoil.value = Check_False
      chkoil.Enabled = Not val
   Else
      chkoil.Enabled = Not val
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "NoReport")
   Err.Raise gErrhandler.LastErrNo, "NoReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sRow As Long
   iMode = Add
   sRow = mCArray.ItemCount
   GridEX1.RowSelected(sRow) = True
   Call stbTab.Click_Tab(0)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SaveOld
   Call stbTab.Click_Tab(0): mskDate.SetFocus

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Or iMode = edit Then
      Call StoreOld
   End If
   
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

Private Sub cmdConDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS201
   Set frm = New frmEMSS201
   frm.docNo = mCArray(GridEX1.row, COL.RENT_DOC_NO)
   Load frm
   Call Openform_Child(frm, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoh_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdSearch_Click
     
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS246
   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS246
   frm.SERVICE_OPTION = "2"
   frm.IGNORE_EQ_STATUS = True
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then Unload frm: GoTo BEFORE_EXIT
      Call ClearField_NonClear_MskDoh_no
      iMode = Initial
      mskDoh_no.Text = frm.DOH_NO
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI: If mskDoh_no.Enabled Then Call stbTab.Click_Tab(0): mskDoh_no.SetFocus
   Unload frm
   Screen.MousePointer = vbDefault
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Function GetDataintomskDoh_no() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sDOH_ID As String
Dim sEQ_TYPE_NAME As String
Dim sSP_ID As String
Dim sEN_TYPE_CODE As String
Dim sRENT_GROUP_NAME As String
   GetDataintomskDoh_no = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If

   If mskDoh_no.Text = sFormat Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then Call stbTab.Click_Tab(0): mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   If Not LoadDataE2_MskDoh_id(mskDoh_no, "3", Label11.Caption, sDOH_ID, , sRENT_GROUP_NAME, , , , sEQ_TYPE_NAME, sSP_ID, sEN_TYPE_CODE) Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then Call stbTab.Click_Tab(0): mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   mDOH_ID = Trim$(sDOH_ID)
   mEQ_TYPE_NAME = Trim$(sEQ_TYPE_NAME)
   mSP_ID = Trim$(sSP_ID)
   mEN_TYPE_CODE = Trim$(sEN_TYPE_CODE)
   mRentGroupName = sRENT_GROUP_NAME
   GetDataintomskDoh_no = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintomskDoh_no")
   Err.Raise gErrhandler.LastErrNo, "GetDataintomskDoh_no", gErrhandler.LastErrMsg
End Function

Private Sub ForeverLocked()
On Error GoTo ErrHandle

   txtCreateUser.Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub

Private Sub LoadDate_into_Grid()
On Error GoTo ErrHandle
Dim errcode As Long

   Call GetData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDate_into_Grid")
   Err.Raise gErrhandler.LastErrNo, "LoadDate_into_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton_Add()
On Error GoTo ErrHandle
Dim ctl As control
Dim strName As String
Dim blnPermission As Boolean
      For Each ctl In Me
         With ctl
            strName = .Name
            If TypeOf ctl Is CommandButton Then
               blnPermission = cBoolTag(.tag)
               Select Case strName
                  Case "cmdAdd"
                     .Visible = True
                     .Enabled = True And blnPermission
                  Case "cmdEdit"
                     .Visible = False
                     .Enabled = False And blnPermission
                  Case "cmdDelete"
                     .Visible = False
                     .Enabled = False And blnPermission
                  Case "cmdSearch"
                     .Visible = True
                     .Enabled = True And blnPermission
               End Select
            End If
         End With
      Next ctl
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_Add")
   Err.Raise gErrhandler.LastErrNo, "SetButton_Add", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData_Doh() As Boolean
On Error GoTo ErrHandle

   ValidateData_Doh = False

   If Not Validate_MskMachine(mskDoh_no, True, Label11.Caption) Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then Call stbTab.Click_Tab(0): mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateData_Doh = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Doh")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Doh", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call chkReport_Click
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SaveOld
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click()
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Dim frm As frmEMSS204_1
   Dim fName As String
   Dim fPath As String
   Set frm = New frmEMSS204_1
   
   Set mSmtis = New clsSmtis
   
   frm.ENABLE_CHKBOX = False
   frm.fromSCREEN = SCREEN_ID
   Load frm
   frm.show vbModal
   If Not frm.isConFirm Then GoTo BEFORE_EXIT
   If Not frm.isChkBox Then GoTo BEFORE_EXIT
   
   fPath = Mid$(frm.filename, 1, InStrRev(frm.filename, "\"))
   fName = Mid$(frm.filename, InStrRev(frm.filename, "\") + 1)

   If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Template) Then
      If Not mSmtis.RecvFile(frmGhost.SmarTISc1, fPath, fName, gTemplateFileIdEc1) Then GoTo BEFORE_EXIT
      Call MsgBox(GetMsg(Export_Complete), vbInformation)
      Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   End If
   
BEFORE_EXIT:
   Set mSmtis = Nothing
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Dim path As String
   Call SelectFile(path)
   Screen.MousePointer = vbHourglass
   If path = "" Then GoTo BEFORE_EXIT
   If Not ImportFile(path) Then GoTo BEFORE_EXIT
   Call MsgBox(GetMsg(Import_Complete), vbInformation)
   
   Screen.MousePointer = vbHourglass
   Call GetData
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ImportFile(path As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim arrData As Collection
Dim pData() As String
Dim tmpData As String
Dim i As Long
Dim j As Long
Dim count As Long
Dim sMonth As String
Dim sYear As String
Dim lastDate As String
Dim lastDohNo As String
Dim sTotalWork As Long
Dim FlagWork As String
Dim sFLAG_WORK As Long
Dim pMsgUpdateCalRent As String

ImportFile = False

   Dim cls As clsImportFile
   Set cls = New clsImportFile
   
   Dim FileData As TextStream
   If Not cls.OpenFile(path, FileData, COL_IMPORT.count) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT

   Set arrData = cls.data
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   count = 0
   
   For i = 1 To arrData.count
      ReDim pData(COL_IMPORT.count) As String
      pData = arrData(i)
      
      tmpData = ""
      
      For j = 0 To COL_IMPORT.count
         tmpData = tmpData & pData(j)
         If Trim$(pData(j)) <> "" Then Exit For
         
      Next j
      
      If tmpData = "" Then GoTo NEXT_LOOP
        
        
      If Not Validate_Import_File(pData, i) Then GoTo BEFORE_EXIT
      lastDohNo = pData(COL_IMPORT.DOH_NO)
      lastDate = pData(COL_IMPORT.DOC_DATE)
      
      
'      sTotalWork = val(pData(COL_IMPORT.WORK_W)) + val(pData(COL_IMPORT.WORK_R)) + _
'                val(pData(COL_IMPORT.WORK_C)) + val(pData(COL_IMPORT.WORK_S)) + _
'                val(pData(COL_IMPORT.WORK_M)) + val(pData(COL_IMPORT.WORK_N)) + _
'                val(pData(COL_IMPORT.WORK_V)) + val(pData(COL_IMPORT.WORK_U)) + _
'                val(pData(COL_IMPORT.WORK_O)) + val(pData(COL_IMPORT.WORK_F)) + _
'                val(pData(COL_IMPORT.WORK_Y))
      sTotalWork = val(pData(COL_IMPORT.WORK_W)) + val(pData(COL_IMPORT.WORK_R)) + _
                val(pData(COL_IMPORT.WORK_C)) + val(pData(COL_IMPORT.WORK_S)) + _
                val(pData(COL_IMPORT.WORK_M)) + val(pData(COL_IMPORT.WORK_N)) + _
                val(pData(COL_IMPORT.WORK_V)) + val(pData(COL_IMPORT.WORK_U)) + _
                val(pData(COL_IMPORT.WORK_O)) + val(pData(COL_IMPORT.WORK_F))
                
      If val(sTotalWork) <> 0 Then
         FlagWork = gSTATUS_OK
      Else
         FlagWork = gSTATUS_CANCEL
      End If

      If Not SASDAddVar_Array(gSASc, pSASD, "ORG_CODE", pData(COL_IMPORT.ORG_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", Format_Machine(pData(COL_IMPORT.DOH_NO), False), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(pData(COL_IMPORT.DOC_DATE)), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_HOLIDAY", pData(COL_IMPORT.FLAG_HOLIDAY), count) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSASc, pSASD, "DRIVER_NAME", pData(COL_IMPORT.DRIVER_NAME), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DRIVER_POS", pData(COL_IMPORT.DRIVER_POS), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "METER_END_OF_DAY", UnFormat_Number(pData(COL_IMPORT.METER_END_OF_DAY), 0), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_W", pData(COL_IMPORT.WORK_W), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_C", pData(COL_IMPORT.WORK_C), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_M", pData(COL_IMPORT.WORK_M), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_V", pData(COL_IMPORT.WORK_V), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_O", pData(COL_IMPORT.WORK_O), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_F", pData(COL_IMPORT.WORK_F), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_R", pData(COL_IMPORT.WORK_R), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_S", pData(COL_IMPORT.WORK_S), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_N", pData(COL_IMPORT.WORK_N), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_U", pData(COL_IMPORT.WORK_U), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_Y", "0", count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_WORK", FlagWork, count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "OIL_TYPE", pData(COL_IMPORT.OIL_TYPE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "OIL_NAME", pData(COL_IMPORT.OIL_NAME), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "OIL_AMOUNT", pData(COL_IMPORT.OIL_AMOUNT), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "REMARK", pData(COL_IMPORT.Remark), count) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSASc, pSASD, "METER_STATUS", pData(COL_IMPORT.METER_STATUS), count) Then GoTo BEFORE_EXIT
      count = count + 1
NEXT_LOOP:
   Next i

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", count) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_ImportEC1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   pData = arrData(arrData.count)
   mskDoh_no.Text = lastDohNo
   sYear = Mid$(lastDate, 7, 4)
   txtYear.Text = sYear
   sMonth = Mid$(lastDate, 4, 2)
   cboMonth.listIndex = val(sMonth) - 1
   Screen.MousePointer = vbHourglass
   If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
ImportFile = True
BEFORE_EXIT:
   Screen.MousePointer = vbHourglass
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportFile")
   Err.Raise gErrhandler.LastErrNo, "ImportFile", gErrhandler.LastErrMsg
End Function

Private Function Validate_Import_File(pData() As String, row As Long) As Boolean
On Error GoTo ErrHandle
   Validate_Import_File = False
   Dim strRow As String
   Dim calHour As Long
   Dim tmp_oilAmount As String

   calHour = 0
   strRow = " บรรทัดที่ " & row + 1 & " "
   
   If Not Validate_Org_FullCode(pData(COL_IMPORT.ORG_CODE), "ศูนย์เครื่องจักรกล" & strRow, True) Then GoTo BEFORE_EXIT
   
   If Not Validate_Machine(pData(COL_IMPORT.DOH_NO), True, "หมายเลขเครื่องจักรกล" & strRow) Then GoTo BEFORE_EXIT
   
   If Trim(pData(COL_IMPORT.DOC_DAY)) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.DOC_DAY)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT.DOC_DAY)) > 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim(pData(COL_IMPORT.DOC_MONTH)) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เดือนที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.DOC_MONTH)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เดือนที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT.DOC_MONTH)) > 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เดือนที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Trim(pData(COL_IMPORT.DOC_YEAR)) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.DOC_YEAR)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT.DOC_YEAR)) > 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีที่บันทึก " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If val(pData(COL_IMPORT.DOC_YEAR)) < 2500 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีที่บันทึก " & strRow, " กรุณาระบุเป็นปี พ.ศ. เท่านั้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pData(COL_IMPORT.DOC_DATE) = Format(pData(COL_IMPORT.DOC_DAY), "0#") & "/" & _
                                Format(pData(COL_IMPORT.DOC_MONTH), "0#") & "/" & _
                                pData(COL_IMPORT.DOC_YEAR)
                                
                                
   If Not Validate_Date(pData(COL_IMPORT.DOC_DATE), True, , "วันที่บันทึก" & strRow, , False) Then GoTo BEFORE_EXIT
   
   If pData(COL_IMPORT.FLAG_HOLIDAY) <> "Y" And pData(COL_IMPORT.FLAG_HOLIDAY) <> "N" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันหยุด " & strRow, " [ Y = วันหยุด , N = ไม่ใช่วันหยุด]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   

   If pData(COL_IMPORT.METER_STATUS) <> "Y" And pData(COL_IMPORT.METER_STATUS) <> "N" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "สภาพมิเตอร์ " & strRow, "[ Y = ใช้ได้ , N = ใช้ไม่ได้]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT.METER_STATUS) = "N" And pData(COL_IMPORT.METER_END_OF_DAY) = "" Then pData(COL_IMPORT.METER_END_OF_DAY) = "0"
   
   If Not IsNumeric(pData(COL_IMPORT.METER_END_OF_DAY)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "มิเตอร์เลิกงาน  " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT.WORK_W) = "" Then pData(COL_IMPORT.WORK_W) = "0"
   If pData(COL_IMPORT.WORK_M) = "" Then pData(COL_IMPORT.WORK_M) = "0"
   If pData(COL_IMPORT.WORK_C) = "" Then pData(COL_IMPORT.WORK_C) = "0"
   If pData(COL_IMPORT.WORK_V) = "" Then pData(COL_IMPORT.WORK_V) = "0"
   If pData(COL_IMPORT.WORK_O) = "" Then pData(COL_IMPORT.WORK_O) = "0"
   If pData(COL_IMPORT.WORK_F) = "" Then pData(COL_IMPORT.WORK_F) = "0"
   If pData(COL_IMPORT.WORK_R) = "" Then pData(COL_IMPORT.WORK_R) = "0"
   If pData(COL_IMPORT.WORK_S) = "" Then pData(COL_IMPORT.WORK_S) = "0"
   If pData(COL_IMPORT.WORK_N) = "" Then pData(COL_IMPORT.WORK_N) = "0"
   If pData(COL_IMPORT.WORK_U) = "" Then pData(COL_IMPORT.WORK_U) = "0"
   'If pData(COL_IMPORT.WORK_Y) = "" Then pData(COL_IMPORT.WORK_Y) = "0"
   
   If Not IsNumeric(pData(COL_IMPORT.WORK_W)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส W " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_M)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส M " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_C)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส C " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_V)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส V " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_O)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส O " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_F)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส F " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_R)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส R " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_S)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส S " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_N)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส N " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT.WORK_U)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส U " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

'   If Not IsNumeric(pData(COL_IMPORT.WORK_Y)) Then
'         Call GetResMsg(0, GetMsg(Invalid_Data, " รหัส Y " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'    End If

   If val(pData(COL_IMPORT.WORK_O)) <> 0 Then
      If Not Validate_Org_FullCode(pData(COL_IMPORT.ORG_CODE), "รหัสศูนย์ฯ ที่ปฏิบัติงานอื่นๆ (O) " & strRow, True) Then GoTo BEFORE_EXIT
   Else
      If Not Validate_Org_FullCode(pData(COL_IMPORT.ORG_CODE), "รหัสศูนย์ฯ ที่ปฏิบัติงานอื่นๆ (O) " & strRow, False) Then GoTo BEFORE_EXIT
   End If
      

   calHour = val(pData(COL_IMPORT.WORK_W)) + val(pData(COL_IMPORT.WORK_M)) + val(pData(COL_IMPORT.WORK_C)) + _
             val(pData(COL_IMPORT.WORK_V)) + val(pData(COL_IMPORT.WORK_O)) + val(pData(COL_IMPORT.WORK_F)) + _
             val(pData(COL_IMPORT.WORK_R)) + val(pData(COL_IMPORT.WORK_S)) + val(pData(COL_IMPORT.WORK_N)) + _
             val(pData(COL_IMPORT.WORK_U))

   'calHour = calHour + val(pData(COL_IMPORT.WORK_Y))

                                
   If IsHoliday(DateDMY2YMD(pData(COL_IMPORT.DOC_DATE))) Then
      pData(COL_IMPORT.FLAG_HOLIDAY) = "Y"
   End If
                          
   If pData(COL_IMPORT.FLAG_HOLIDAY) = "N" Then
      If calHour < C_HOURPERDAY Then
         Call MsgBox(GetMsg(Invalid_Cal_Hour7, "ชั่วโมงทั้งหมด ") & strRow, vbCritical, MSG_TITLE_CRITICAL)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If calHour > 24 Then
      Call GetResMsg(0, GetMsg(Invalid_Cal_Hour24, "ชั่วโมงทั้งหมด ") & strRow, , vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

'   If pData(COL_IMPORT.OIL_TYPE) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "น้ำมันเชื้อเพลิง " & strRow, "[ 1 = เบนซิล Benzine oil , 2 = ดีเซล Diesel oil , 3 = อื่น ๆ other oil]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
   
   If pData(COL_IMPORT.OIL_TYPE) <> "" And pData(COL_IMPORT.OIL_TYPE) <> "1" And pData(COL_IMPORT.OIL_TYPE) <> "2" And pData(COL_IMPORT.OIL_TYPE) <> "3" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "น้ำมันเชื้อเพลิง " & strRow, "[ 1 = เบนซิล Benzine oil , 2 = ดีเซล Diesel oil , 3 = อื่น ๆ other oil]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT.OIL_TYPE) = "3" Then
      If pData(COL_IMPORT.OIL_NAME) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อน้ำมันเชื้อเพลิง " & strRow & " เนื่องจากเป็นชนิดอื่น ๆ ต้องระบุชื่อ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   If pData(COL_IMPORT.OIL_TYPE) <> "" Then
      If pData(COL_IMPORT.OIL_AMOUNT) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนลิตร " & strRow & " เพราะเลือกแบบเติมน้ำมันเชื้อเพลิง "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Not IsNumeric(pData(COL_IMPORT.OIL_AMOUNT)) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนลิตร " & strRow), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If val(pData(COL_IMPORT.OIL_AMOUNT)) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนลิตร " & strRow & " ในการเติมน้ำมันเชื้อเพลิง ต้องมากกว่า 0 ลิตร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Else
         tmp_oilAmount = Format_Number(Trim$(pData(COL_IMPORT.OIL_AMOUNT)), 0, True)
         If Len(tmp_oilAmount) > 6 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนลิตร " & strRow & " จำนวนลิตร [ตัวเลขทศ 5 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If pData(COL_IMPORT.OIL_TYPE) = "1" Or pData(COL_IMPORT.OIL_TYPE) = "2" Then
      If pData(COL_IMPORT.OIL_NAME) <> "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ชื่อน้ำมันเชื้อเพลิง " & strRow, " กรณีเลือกน้ำมันชนิด เบนซิล (Benzine oil) หรือ ดีเซล (Diesel oil) ไม่ต้องระบุชนิดน้ำมัน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   'Dim oilType As String
   'Dim oilName As String
   'oilType = pData(COL_IMPORT.OIL_TYPE)
   'oilName = pData(COL_IMPORT.OIL_NAME)

   If pData(COL_IMPORT.OIL_TYPE) = "" Then
      If pData(COL_IMPORT.OIL_NAME) <> "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ชื่อน้ำมันเชื้อเพลิง " & strRow, "เพราะเลือกแบบไม่เติมน้ำมันเชื้อเพลิง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If pData(COL_IMPORT.OIL_AMOUNT) <> "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนลิตร " & strRow, " เพราะเลือกแบบไม่เติมน้ำมันเชื้อเพลิง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      pData(COL_IMPORT.OIL_TYPE) = "3"
   End If

   
   Validate_Import_File = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Import_File")
   Err.Raise gErrhandler.LastErrNo, "Validate_Import_File", gErrhandler.LastErrMsg
End Function

Private Function SelectFile(PathName As String)
On Error GoTo ErrHandle

   importFromCsv.filename = ""
   importFromCsv.DialogTitle = "ระบุชื่อ File"
   importFromCsv.InitDir = gAppPathReport
   importFromCsv.DefaultExt = "csv"
   importFromCsv.Flags = cdlOFNOverwritePrompt
   importFromCsv.Filter = "CSV (*.csv)|*.csv"
   importFromCsv.FilterIndex = 1
   importFromCsv.ShowOpen
     
   PathName = importFromCsv.filename

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFIle")
   Err.Raise gErrhandler.LastErrNo, "SelectFIle", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim errcode As Long
Dim frm As frmEMSS204_1
Dim mClsReport As clsReport
Dim tmpArray As CgrdArray
Dim isChk As Boolean
Dim sFileName As String
   Load frmPreview
   Set frm = New frmEMSS204_1
   frm.ENABLE_CHKBOX = True
   Load frm
   frm.show vbModal
   If Not frm.isConFirm Then GoTo BEFORE_EXIT
   sFileName = frm.filename
   isChk = frm.isChkBox
'#############  Load Form Preview ################
   
      
   Set mClsReport = New clsRptEMSS204

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Call CloneCGridArray(mCArray, tmpArray)
   Call mClsReport.AddParam(cboMonth.Text, "MONTH_NAME")
   Call mClsReport.AddParam(txtYear.Text, "YEAR")
   Call mClsReport.AddParam(mskDoh_no.Text, "DOH_NO")
   Set mClsReport.CGridArray = tmpArray
   
   
   If isChk Then
      If Not ValidateFileName(Trim$(sFileName)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(sFileName)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   Unload frm
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not MycmdSave_Click Then GoTo BEFORE_EXIT

   If iMode = Add And edit Then
      If Not SaveOld Then
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         Call FocusGrid
         GoTo BEFORE_EXIT
      End If
      
      Call stbTab.Click_Tab(0): mskDate.SetFocus
      If mFlag_Con = gSTATUS_CANCEL Then
         Call MsgBox(GetMsg(No_Data_for_Rent), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

   End If
   
   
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

Private Function MycmdSave_Click() As Boolean
On Error GoTo ErrHandle
Dim sDate As String
Dim errcode As Long
Dim sRow As Long
Dim iRow As Long

   sRow = GridEX1.row

   MycmdSave_Click = False

   If Not ValidateData Then GoTo BEFORE_EXIT
      sDate = Trim$(mskDate.Text)
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      mLock.LockUI
      If Not LoadData(errcode) Then GoTo BEFORE_EXIT
      GridEX1.row = mCArray.FindPattern(0, mDATE_OLD)

      iRow = mCArray.ItemCount
      GridEX1.RowSelected(iRow) = True
      iMode = Add
      Call SetButton(iMode)
   End If
   If iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
      Call LoadDate_into_Grid
      If GridEX1.ItemCount <> 0 Then
         GridEX1.row = sRow
         mLock.UnlockUI: Call GridEx1_RowColChange(GridEX1.row, 1): mLock.LockUI
      End If
   End If
  
   MycmdSave_Click = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSave_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSave_Click", gErrhandler.LastErrMsg
End Function

Private Sub cmdSavePeriod_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim month As String
   Dim frm As frmEMSS266
   Set frm = New frmEMSS266
   frm.DOHNAME = mRentGroupName
   frm.YEAR = Trim$(txtYear.Text)
   frm.DOHID = mDOH_ID
   frm.DOHNO = mskDoh_no.Text
   frm.METER_STATUS = mCArray(GridEX1.row, COL.METER_STATUS)
   frm.OIL_TYPE = mCArray(GridEX1.row, COL.OIL_TYPE)
   Call GetIndexOfCboMonth(cboMonth, month)
   frm.month = month
   Load frm
   
   frm.show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   Call GetData
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSavePeriod_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdSearch_Click
   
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

Private Sub cmdShowData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Validate_Search Then GoTo BEFORE_EXIT
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShowData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUpdateMeter_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS265
   Dim tmp As String
   
   Set frm = New frmEMSS265
  
   frm.DOHNAME = mRentGroupName
   frm.DOHID = mDOH_ID
   frm.monthName = cboMonth.Text
   Call GetIndexOfCboMonth(cboMonth, tmp)
   frm.month = tmp
   frm.YEAR = txtYear.Text
   frm.DOHNO = mskDoh_no.Text
   
   Load frm
   
   
   frm.show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   Call GetData
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateMeter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUse_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS276
   Set frm = New frmEMSS276
   
   frm.docNo = mCArray(GridEX1.row, COL.USE_DOC_NO)
   Load frm
   Call Openform_Child(frm, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUse_Click")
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

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call Refresh_Tab_Control(Me)
   Call setTab
   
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

   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDoh_id.tag = "SEARCH"
   cmdImport.tag = "IMPORT"
   cmdPrint.tag = "PRINT"
   cmdExport.tag = "EXPORT"
   cmdShowData.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True, True)
   
   cmdShowData.Enabled = cBoolTag(cmdShowData.tag)
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Call InitGrid

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDoh_no.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskDoh_no.Mask = gConstMachineMask8
   End If
   
   'If gEC1WorkYFlag Then
   '   Label1.Visible = True
   '   txt_Y.Visible = True
   'Else
   '   Label1.Visible = False
   '   txt_Y.Visible = False
   'End If
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call Set_TabMenu
   Call LoadComboMonth(cboMonth)
   
   mORG_ID = gUser.ORG_ID
   Org_Center = gUser.Org_Center
     
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)

   fraoil.Visible = False
   'แสดงชนิดน้ำมัน
   Call iSetoil(1)
   Call SetColor
   Call LoadCboReason
   cboEmp_name.Clone = gCboOfficer
   cboEmp_name.LockLevel = cbsOffice
   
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

Private Sub SetColor()
On Error GoTo ErrHandle
   optMeter(0).BackColor = COLOR_TAB_PANEL
   optMeter(1).BackColor = COLOR_TAB_PANEL
   opt1.BackColor = COLOR_TAB_PANEL
   opt2.BackColor = COLOR_TAB_PANEL
   opt3.BackColor = COLOR_TAB_PANEL
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetColor")
   Err.Raise gErrhandler.LastErrNo, "SetColor", gErrhandler.LastErrMsg
End Sub

Private Sub iSetoil(bType As Boolean)
On Error GoTo ErrHandle

   txtOld_name.Visible = bType
   lblType_oil.Visible = bType
   txtOld_name.Text = ""
   txtOld_amount.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "iSetoil")
   Err.Raise gErrhandler.LastErrNo, "iSetoil", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS246 = Nothing
   Set frmEMSS229 = Nothing
   Set frmEMSS236 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FocusGrid()
On Error GoTo ErrHandle
   
Dim sAmount As String
Dim sOld_Type As String
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Or GridEX1.row <= 0 Then GoTo BEFORE_EXIT
   mskDate.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.DOC_DATE)
   chkHoliday.value = mCArray(GridEX1.RowIndex(GridEX1.row), COL.FLAG_HOLIDAY)
   txtRoad_no.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.ROAD_NO)
   txtKilometer.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.ROAD_KM)
   txt_W.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_W)
   txt_C.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_C)
   txt_M.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_M)
   txt_V.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_V)
   txt_O.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_O)
   txt_F.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_F)
   txt_R.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_R)
   txt_S.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_S)
   txt_N.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_N)
   txt_U.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_U)
   txt_Y.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.WORK_Y)
'   If mCArray(GridEX1.RowIndex(GridEX1.row), COL.RENT_ID) <> "" Then
'      txt_Y.Enabled = False
'   Else
'      txt_Y.Enabled = True
'   End If
   
   txtCause.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.cause)
   txtRemark.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.Remark)

   Select Case mCArray(GridEX1.RowIndex(GridEX1.row), COL.METER_STATUS)
      Case gSTATUS_OK
         optMeter(0).value = True
         txtMeter_EOD.Enabled = optMeter(0).value
         txtMeter_EOD.Text = UnFormat_Number(mCArray(GridEX1.RowIndex(GridEX1.row), COL.METER_END_OF_DAY), 0)
      Case gSTATUS_CANCEL
         optMeter(1).value = True
         txtMeter_EOD.Enabled = optMeter(0).value
         txtMeter_EOD.Text = 0
   End Select


   cboEmp_name.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.DRIVER_NAME)
   txtEmpPos.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.DRIVER_POS)
   If mCArray(GridEX1.row, COL.NOT_READY_CAUSE) <> "" Then
      cboReason.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.NOT_READY_CAUSE)
   Else
      cboReason.Text = ""
   End If
   
   sAmount = mCArray(GridEX1.RowIndex(GridEX1.row), COL.OIL_AMOUNT)
   If sAmount <> "" Then
      chkoil.value = Check_True
      fraoil.Visible = True
      sOld_Type = mCArray(GridEX1.RowIndex(GridEX1.row), COL.OIL_TYPE)
      Select Case sOld_Type
         Case Type_Benzine
            opt1.value = True
            lblType_oil.Visible = False
            txtOld_name.Visible = False
            txtOld_name.Text = ""
         Case Type_Diesel
            opt2.value = True
            lblType_oil.Visible = False
            txtOld_name.Visible = False
            txtOld_name.Text = ""
         Case Type_Other
            opt3.value = True
            lblType_oil.Visible = True
            txtOld_name.Visible = True
            txtOld_name.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.OIL_NAME)
      End Select
      Label32.Visible = True
      txtOld_amount.Visible = True
      txtOld_amount.Text = sAmount


   Else
      chkoil.value = Check_False
      fraoil.Visible = False
      lblType_oil.Visible = False
      txtOld_name.Visible = False
      txtOld_name.Text = ""
      Label32.Visible = False
      txtOld_amount.Visible = False
      txtOld_amount.Text = ""
   End If
   
   txtOther_Org_Code.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.OTHER_ORG_CODE)
   txtCreateUser.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.Create_User)
   txtCreateDate.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.Update_User)
   txtUpdateDate.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.UPDATE_DATETIME)
   
   If mCArray(GridEX1.RowIndex(GridEX1.row), COL.FLAG_REPORT) = "Y" Then
      chkReport.value = Check_False
   Else
      chkReport.value = Check_True
   End If
   If mCArray(GridEX1.row, COL.FLAG_READY_USE) = gSTATUS_OK Then
      optUse(0).value = True
      optUse(1).value = False
   ElseIf mCArray(GridEX1.RowIndex(GridEX1.row), COL.FLAG_READY_USE) = gSTATUS_CANCEL Then
      optUse(1).value = True
      optUse(0).value = False
   Else
      optUse(0).value = False
      optUse(1).value = False
   End If
   
'   If val(chkReport.value) <> 0 Then
'      optUse(0).Enabled = True And (iMode = Add Or iMode = edit)
'      optUse(1).Enabled = True And (iMode = Add Or iMode = edit)
      If optUse(1).value Then cboReason.Enabled = True And (iMode = Add Or iMode = edit)
'   End If
   
   
   txtDocDate.Text = mCArray(GridEX1.row, COL.DOC_DATE)
   txtRentDocNo.Text = mCArray(GridEX1.row, COL.RENT_DOC_NO)
   txtRentDocDate.Text = mCArray(GridEX1.row, COL.RENT_DOC_DATE)
   txtUseDocNo.Text = mCArray(GridEX1.row, COL.USE_DOC_NO)
   txtUseDocDate.Text = mCArray(GridEX1.row, COL.USE_DOC_DATE)
   
   txtEQSetTypeCode.Text = mCArray(GridEX1.row, COL.EQ_SET_TYPE_CODE)
   txtEQSetTypeName.Text = mCArray(GridEX1.row, COL.EQ_SET_TYPE_NAME)
   txtOwnOrgCode.Text = mCArray(GridEX1.row, COL.OWN_ORG_CODE)
   txtOwnOrgName.Text = mCArray(GridEX1.row, COL.OWN_ORG_NAME)
   txtRentOrgCode.Text = mCArray(GridEX1.row, COL.RENT_CON_ORG_CODE)
   txtRentOrgName.Text = mCArray(GridEX1.row, COL.RENT_CON_ORG_NAME)
   Call Calculate_Hour
   
   If (mCArray(GridEX1.row, COL.EDIT_FLAG) = "Y") Then
      cmdEdit.Enabled = True And cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = True And cBoolTag(cmdDelete.tag)
      'cmdAdd.enabled = True And cBoolTag(cmdAdd.tag)
      'cmdUpdateMeter.enabled = True 'And cBoolTag(cmdAdd.tag)
      'cmdSavePeriod.enabled = True 'And cBoolTag(cmdSavePeriod.tag)
   Else
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      'cmdAdd.enabled = False
      'cmdUpdateMeter.enabled = False
      'cmdSavePeriod.enabled = False
   End If
   
   If mCArray(GridEX1.row, COL.RENT_DOC_NO) <> "" Then
      cmdConDetail.Enabled = True
   Else
      cmdConDetail.Enabled = False
   End If
   
   If mCArray(GridEX1.row, COL.USE_DOC_NO) <> "" Then
      cmdUse.Enabled = True
   Else
      cmdUse.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub


Private Sub GridEx1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call FocusGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEx1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle

   Dim bIsHoliday As Boolean
   Dim tmp As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode <> Add And iMode <> edit Then GoTo BEFORE_EXIT
   If Len(Replace(mskDate.Text, "_", "")) <> 10 Then GoTo BEFORE_EXIT
   If Validate_Date(mskDate.Text, True, , "วันที่", , False) Then
      tmp = DateDMY2YMD(mskDate.Text)
      bIsHoliday = IsHoliday(tmp)
      chkHoliday.value = IIf(bIsHoliday, 1, 0)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDoh_no_Change()
On Error GoTo ErrHandle

   If iMode = Ready Then
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call ClearField_NonClear_MskDoh_no
      mLock.UnlockUI
      Call stbTab.Click_Tab(0)
   End If
   If iMode = Initial Then
      mDOH_ID = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDoh_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_no_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mskDoh_no.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyDown_Permission(cmdDoh_id.tag, KeyCode) Then GoTo BEFORE_EXIT
   If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opt1_Click()
On Error GoTo ErrHandle
   Call iSetoil(False)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "opt1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opt2_Click()
On Error GoTo ErrHandle
   Call iSetoil(False)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "opt2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opt3_Click()
On Error GoTo ErrHandle
   Call iSetoil(True)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "opt3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   
   
   Select Case p_iActMode
   
      Case Initial
      
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtYear.Name Then
               obj.Locked = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
               obj.value = 0
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = False
               obj.value = 0
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = mskDate.Name Then
                  obj.Enabled = False
                  obj.Text = ClearMskEd(obj)
               ElseIf obj.Name = mskDoh_no.Name Then
                  obj.Enabled = True
                  obj.tag = ""
               End If
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            If TypeOf obj Is ComboBox And obj.Name <> cboMonth.Name Then
               obj.Enabled = False
            End If
         Next obj
         GridEX1.Enabled = False
         cmdAdd.Visible = False
         txtYear.Locked = False
         cboMonth.Enabled = True
         cmdDoh_id.Enabled = cBoolTag(cmdDoh_id.tag)
         cmdDate.Enabled = False
         optMeter(0).value = True
         opt2.value = True
         cmdUpdateMeter.Enabled = False
         cmdSavePeriod.Enabled = False
         cmdConDetail.Enabled = False
         cmdUse.Enabled = False
         cmdImport.Enabled = cBoolTag(cmdImport.tag)
         cmdExport.Enabled = cBoolTag(cmdExport.tag)
      
         Call ForeverLocked
         
      Case Add
      
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtYear.Name Then
               obj.Locked = False
               If obj.Name = txt_W.Name Or obj.Name = txt_C.Name Or obj.Name = txt_M.Name _
                  Or obj.Name = txt_V.Name Or obj.Name = txt_O.Name Or obj.Name = txt_F.Name _
                  Or obj.Name = txt_R.Name Or obj.Name = txt_S.Name Then
                  obj.Text = "0"
               Else
                  obj.Text = ""
               End If
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
               obj.value = 0
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = True
               obj.value = 0
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = mskDate.Name Then
                  obj.Enabled = True
                  obj.Text = ClearMskEd(obj)
               ElseIf obj.Name = mskDoh_no.Name Then
                  obj.Enabled = False
               End If
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
            If TypeOf obj Is ComboBox And obj.Name <> cboMonth.Name Then
               obj.Enabled = True
            End If
         Next obj
         GridEX1.Enabled = False
         txtYear.Locked = True
         cboMonth.Enabled = False
         cmdDoh_id.Enabled = False
         cmdDate.Enabled = True
         optMeter(0).value = True
         txtMeter_EOD.Enabled = True
         opt2.value = True
         fraoil.Visible = False
         If Trim$(txt_W.Text) = "" Then txt_W.Text = "0"
         If Trim$(txt_C.Text) = "" Then txt_C.Text = "0"
         If Trim$(txt_M.Text) = "" Then txt_M.Text = "0"
         If Trim$(txt_V.Text) = "" Then txt_V.Text = "0"
         If Trim$(txt_O.Text) = "" Then txt_O.Text = "0"
         If Trim$(txt_F.Text) = "" Then txt_F.Text = "0"
         If Trim$(txt_R.Text) = "" Then txt_R.Text = "0"
         If Trim$(txt_S.Text) = "" Then txt_S.Text = "0"
         
         If Trim$(txt_N.Text) = "" Then txt_N.Text = "0"
         If Trim$(txt_U.Text) = "" Then txt_U.Text = "0"
         If Trim$(txt_Y.Text) = "" Then txt_Y.Text = "0"
         Call Calculate_Hour
         Call ForeverLocked
         
         chkoil.value = Check_True
         cmdUpdateMeter.Enabled = True
         cmdSavePeriod.Enabled = True
         cmdConDetail.Enabled = False
         cmdUse.Enabled = False
         Call CheckOilChange
         optUse(0).Enabled = True
         optUse(1).Enabled = True
         optUse(0).value = True
         cboReason.Enabled = False
         cmdImport.Enabled = False
         cmdExport.Enabled = False
         chkReport.Enabled = False
         
         mLock.UnlockUI: If mskDate.Enabled Then Call stbTab.Click_Tab(0): mskDate.SetFocus
      
      Case edit
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtYear.Name Then
               obj.Locked = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = True
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = mskDate.Name Then
                  obj.Enabled = False
               ElseIf obj.Name = mskDoh_no.Name Then
                  obj.Enabled = False
               End If
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
            If TypeOf obj Is ComboBox And obj.Name <> cboMonth.Name Then
               obj.Enabled = True
            End If
         Next obj
         GridEX1.Enabled = False
         txtYear.Locked = True
         cboMonth.Enabled = False
         cmdDoh_id.Enabled = False
         cmdDate.Enabled = False
         cmdUpdateMeter.Enabled = True
         cmdSavePeriod.Enabled = True
         cmdConDetail.Enabled = False
         cmdUse.Enabled = False
         Call ForeverLocked
         mLock.UnlockUI: If cboEmp_name.Enabled Then Call stbTab.Click_Tab(0): cboEmp_name.SetFocus
         optUse(0).Enabled = True
         optUse(1).Enabled = True
         cboReason.Enabled = False
         cmdImport.Enabled = False
         cmdExport.Enabled = False
         
         If mCArray(GridEX1.RowIndex(GridEX1.row), COL.RENT_ID) <> "" And mCArray(GridEX1.RowIndex(GridEX1.row), COL.FLAG_REPORT) = "N" Then
            chkReport.Enabled = True
         Else
            chkReport.Enabled = False
         End If
         
                  
      Case Ready
      
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtYear.Name Then
               obj.Locked = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = mskDate.Name Then
                  obj.Enabled = False
               ElseIf obj.Name = mskDoh_no.Name Then
                  obj.Enabled = True
               End If
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            If TypeOf obj Is ComboBox And obj.Name <> cboMonth.Name Then
               obj.Enabled = False
            End If
         Next obj
         GridEX1.Enabled = True
         txtYear.Locked = False
         cboMonth.Enabled = True
         cmdUpdateMeter.Enabled = False
         cmdSavePeriod.Enabled = False
         cmdConDetail.Enabled = True
         cmdUse.Enabled = True
         cmdDoh_id.Enabled = cBoolTag(cmdDoh_id.tag)
         cmdImport.Enabled = cBoolTag(cmdImport.tag)
         cmdExport.Enabled = cBoolTag(cmdExport.tag)
         Call ForeverLocked
   End Select
   If optUse(1).Enabled Then
      If optUse(1).value Then
         cboReason.Enabled = True
      Else
         cboReason.Enabled = False
      End If
   Else
      cboReason.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub optMeter_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 0 Then
      txtMeter_EOD.Enabled = optMeter(0).value
      txtMeter_EOD.Text = ""
      mLock.UnlockUI
      Call stbTab.Click_Tab(0): txtMeter_EOD.SetFocus
   Else
      txtMeter_EOD.Enabled = optMeter(0).value
      txtMeter_EOD.Text = 0
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optMeter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition


   Call Grid_Init_Default(GridEX1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วัน/เดือน/ปี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "วันหยุด", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขสายทาง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กิโลเมตร", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "W", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "M", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "C", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "V", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "O", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "R", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "S", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "N", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "U", 1, jgexAlignRight)
   'If gEC1WorkYFlag Then
   '   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Y", 1, jgexAlignRight)
   'Else
   '   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 1, jgexAlignRight, , , False)
   'End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Y", 1, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์เลิกงาน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรต้นสังกัด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้ให้เช่า", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สัญญาเช่า/ใช้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ขอใช้", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ไม่มีการรายงาน", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พร้อมใช้/ ไม่พร้อมใช้", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สาเหตุ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EDIT_FLAG", 2, jgexAlignLeft, , , False)

   m_TotalWidth = 18
   Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)

   Call mCArray.init(COL.COL_COUNT)
   Call mCGridEX.InitObject(GridEX1, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
 
   GridEX1.Columns(COL.DOC_DATE + 1).Width = 1180 '1275
   GridEX1.Columns(COL.FLAG_HOLIDAY + 1).Width = 630
   GridEX1.Columns(COL.ROAD_NO + 1).Width = 1380
   GridEX1.Columns(COL.ROAD_KM + 1).Width = 1000
   GridEX1.Columns(COL.WORK_M + 1).Width = 500 '630
   GridEX1.Columns(COL.WORK_C + 1).Width = 500
   GridEX1.Columns(COL.WORK_V + 1).Width = 500
   GridEX1.Columns(COL.WORK_O + 1).Width = 500
   GridEX1.Columns(COL.WORK_F + 1).Width = 500
   GridEX1.Columns(COL.WORK_R + 1).Width = 500
   GridEX1.Columns(COL.WORK_S + 1).Width = 500
   GridEX1.Columns(COL.WORK_N + 1).Width = 500
   GridEX1.Columns(COL.WORK_U + 1).Width = 500
   GridEX1.Columns(COL.WORK_W + 1).Width = 500
   GridEX1.Columns(COL.WORK_Y + 1).Width = 500
   
   GridEX1.Columns(COL.METER_END_OF_DAY + 1).Width = 1275
   GridEX1.Columns(COL.OWN_ORG_NAME + 1).Width = 2565
   GridEX1.Columns(COL.RENT_CON_ORG_NAME + 1).Width = 2970
   GridEX1.Columns(COL.FLAG_RENT_CON + 1).Width = 1275
   GridEX1.Columns(COL.RENT_DOC_NO + 1).Width = 1890
   GridEX1.Columns(COL.INSTAL_NO + 1).Width = 720
   GridEX1.Columns(COL.USE_DOC_NO + 1).Width = 1395
   GridEX1.Columns(COL.FLAG_REPORT_DESC + 1).Width = 1455
   GridEX1.Columns(COL.FLAG_READY_USE_DESC + 1).Width = 1785
   GridEX1.Columns(COL.cause + 1).Width = 1410


   Set fmtCon = GridEX1.FmtConditions.Add(COL.EDIT_FLAG + 1, jgexEqual, "N")
   fmtCon.FormatStyle.BackColor = COLOR_DISABLED_TEXT



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 0
      End If
      If TypeOf obj Is OptionButton Then
         obj.value = 0
      End If
      If TypeOf obj Is ComboBox Or TypeOf obj Is ComboSelect Then
         obj.listIndex = -1
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate.Name Then
            obj.Enabled = False
         ElseIf obj.Name = mskDoh_no.Name Then
            obj.Enabled = True
         End If
            obj.Text = ClearMskEd(obj)
      End If
   Next obj
   optMeter(0).value = True
   opt2.value = True
   mDOH_ID = ""
   mEQ_TYPE_NAME = ""
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_NonClear_MskDoh_no()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.Name <> txtYear.Name Then
         obj.Text = ""
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 0
      End If
      If TypeOf obj Is OptionButton Then
         obj.value = 0
      End If
      If TypeOf obj Is MaskEdBox And obj.Name = mskDate.Name Then
         obj.Text = ClearMskEd(obj)
      End If
      If TypeOf obj Is ComboBox And obj.Name <> cboMonth.Name Then
         obj.listIndex = -1
      End If
      If TypeOf obj Is ComboSelect Then
         obj.listIndex = -1
         obj.Text = ""
      End If
   Next obj
   optMeter(0).value = True
   opt2.value = True
   mEQ_TYPE_NAME = ""
   mCArray.Clear
   mCGridEX.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_MskDoh_no")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_MskDoh_no", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_NonClear_mDOH_ID()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.Name <> txtYear.Name Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 0
      End If
      If TypeOf obj Is OptionButton Then
         obj.value = 0
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate.Name Then
            obj.Enabled = False
            obj.Text = gConstMskDate
         End If
      End If
   Next obj
   optMeter(0).value = True
   opt2.value = True
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_mDOH_ID")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_mDOH_ID", gErrhandler.LastErrMsg
End Sub
Private Sub StoreOld(Optional ShowDataNotFound As Boolean = True)
On Error GoTo ErrHandle

   If mCArray.ItemCount <> 0 Then
      Call GetData(ShowDataNotFound)
   Else
      Call ClearField_NonClear_mDOH_ID
   End If
   If GridEX1.ItemCount = 0 Then
      iMode = Initial
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
      Call SetButton_Add
      mLock.UnlockUI: If mskDoh_no.Enabled Then Call stbTab.Click_Tab(0): mskDoh_no.SetFocus
   Else
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      mLock.UnlockUI: If mskDoh_no.Enabled Then Call stbTab.Click_Tab(0): mskDoh_no.SetFocus
   End If
   
   'GridEX1.Row = mCArray.FindPattern(0, mDATE_OLD)
   
   If GridEX1.row = 1 Then
      mLock.UnlockUI:   Call GridEx1_RowColChange(1, 1): mLock.LockUI
      GridEX1.RowSelected(0) = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StoreOld")
   Err.Raise gErrhandler.LastErrNo, "StoreOld", gErrhandler.LastErrMsg
End Sub

Private Function IsHoliday(pInternalDate As String) As Boolean
'หาวันหยุด (เสาร์ - อาทิตย์)
On Error GoTo ErrHandle
   
   IsHoliday = False
   
   Dim Y As Integer
   Dim m As Integer
   Dim d As Integer
   Dim tmpDate As Date
   Dim bIsHoliday As Boolean
   
      Y = Mid(pInternalDate, 1, 4)
      m = Mid(pInternalDate, 6, 2)
      d = Mid(pInternalDate, 9, 2)
      tmpDate = DateSerial(Y, m, d)
      Select Case Weekday(tmpDate, vbSunday)
         Case 1, 7
            bIsHoliday = True
         Case Else
            bIsHoliday = False
      End Select
   
   IsHoliday = bIsHoliday

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsHoliday")
   Err.Raise gErrhandler.LastErrNo, "IsHoliday", gErrhandler.LastErrMsg
End Function

Private Function SaveOld() As Boolean
On Error GoTo ErrHandle
Dim sAmount As String
Dim sOld_Type As String
Dim tmp As String
Dim bIsHoliday As Boolean

   mDATE_OLD = mCArray(GridEX1.RowIndex(GridEX1.row), COL.DOC_DATE)
'new after train By Taweewat 06/10/2547
   If iMode = edit Then
      mLock.UnlockUI
      Call stbTab.Click_Tab(0): txtRoad_no.SetFocus
   End If
   If mDATE_OLD <> "" And iMode = Add Then
      tmp = DateDMY2YMD(mDATE_OLD)
      tmp = AddDate(tmp, 1)
      
'      bIsHoliday = IsHoliday(tmp)
'      ChkHoliday.Value = IIf(bIsHoliday, 1, 0)
      
      
      If mSP_ID = 2 Then
         optMeter(0).value = False
         optMeter(1).value = True
         txtMeter_EOD.Enabled = False
         txtMeter_EOD.Text = "0"
      Else
         optMeter(0).value = True
         optMeter(1).value = False
         txtMeter_EOD.Enabled = True
         txtMeter_EOD.Text = ""
         txtMeter_EOD.Text = mCArray(GridEX1.RowIndex(mCArray.ItemCount), COL.METER_END_OF_DAY)
         If txtMeter_EOD.Text = "0" Then
            txtMeter_EOD.Text = ""
         End If
      End If
      
      sAmount = mCArray(GridEX1.RowIndex(mCArray.ItemCount), COL.OIL_AMOUNT)
      If sAmount <> "" Then
         chkoil.value = Check_True
         fraoil.Visible = True
         sOld_Type = mCArray(GridEX1.RowIndex(mCArray.ItemCount), COL.OIL_TYPE)
         Select Case sOld_Type
            Case Type_Benzine
               opt1.value = True
               lblType_oil.Visible = False
               txtOld_name.Visible = False
               txtOld_name.Text = ""
            Case Type_Diesel
               opt2.value = True
               lblType_oil.Visible = False
               txtOld_name.Visible = False
               txtOld_name.Text = ""
            Case Type_Other
               opt3.value = True
               lblType_oil.Visible = True
               txtOld_name.Visible = True
               txtOld_name.Text = mCArray(GridEX1.RowIndex(mCArray.ItemCount), COL.OIL_NAME)
         End Select
         Label32.Visible = True
         txtOld_amount.Visible = True
         txtOld_amount.Text = sAmount

      Else
         chkoil.value = Check_False
         fraoil.Visible = False
         lblType_oil.Visible = False
         txtOld_name.Visible = False
         txtOld_name.Text = ""
         Label32.Visible = False
         txtOld_amount.Visible = False
         txtOld_amount.Text = ""
      End If
   Else
      If mDATE_OLD <> "" And iMode = edit Then
         Select Case mCArray(GridEX1.RowIndex(GridEX1.row), COL.METER_STATUS)
         Case gSTATUS_OK
            optMeter(0).value = True
            txtMeter_EOD.Enabled = optMeter(0).value
            txtMeter_EOD.Text = mCArray(GridEX1.RowIndex(GridEX1.row), COL.METER_END_OF_DAY)
         Case gSTATUS_CANCEL
            optMeter(1).value = True
            txtMeter_EOD.Enabled = optMeter(0).value
            txtMeter_EOD.Text = 0
         End Select
      Else
         If mSP_ID = "2" Then
            optMeter(0).value = False
            optMeter(1).value = True
            txtMeter_EOD.Enabled = False
            txtMeter_EOD.Text = "0"
         Else
            optMeter(0).value = True
            optMeter(1).value = False
            txtMeter_EOD.Enabled = True
            txtMeter_EOD.Text = ""
         End If
      End If
   End If
   
   
'   If val(chkReport.value) <> 0 Then
'      optUse(0).Enabled = True
'      optUse(1).Enabled = True
'   End If
   
   If Mid(DateDMY2YMD(mDATE_OLD), 6, 2) <> Mid(tmp, 6, 2) Then
      SaveOld = False
   Else
      SaveOld = True
      mskDate.Text = IIf(tmp <> "", ThaiDate(tmp), gConstMskDate)
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
End Function
Private Function LoadData(ByRef errcode As Long, Optional ShowDataNotFound As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pCode As String: Dim pMsg As String: Dim pMsgDetail As String
Dim pData() As String, pDataReturn() As String
Dim i As Long, lngRowCount As Long, lngColCount As Long
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
Dim sDOH_ID As String: Dim sBUDGET_YEAR As String
Dim sStatus As String ': Dim sFlag_Con As String  kam comment
Dim month As String
Dim YEAR As String
Dim cls As clsPipeData
Dim dupDocDate As Long

   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   Call GetIndexOfCboMonth(cboMonth, month)
   YEAR = Trim$(txtYear.Text)
   sDOH_ID = Trim$(mDOH_ID)
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR", YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MONTH", month) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_LstEC1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   Else
   
      pCode = SASDGetValue(gSASc, rcode, "RET_CODE")
      If pCode = RET_DATA_NOT_FOUND Then
         pMsgDetail = " บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ ปี " & txtYear.Text & " เดือน " & cboMonth.Text & vbNewLine & " กรุณาจัดทำบันทึกการปฏิบัติงาน หรือ เปลี่ยนแปลงเงื่อนไขในการค้นหา "
      Else
         pMsgDetail = ""
      End If
      
      If Not SASDShow_Return_Get(gSASc, rcode, errcode, , ShowDataNotFound, "บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ") Then GoTo BEFORE_EXIT
   End If
   
   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, COL.COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.OWN_ORG_ID, "OWN_ORG_ID")
   Call cls.SetValue(COL.OWN_ORG_CODE, "OWN_ORG_CODE")
   Call cls.SetValue(COL.OWN_ORG_NAME, "OWN_ORG_NAME")
   Call cls.SetValue(COL.RENT_CON_ORG_ID, "RENT_CON_ORG_ID")
   Call cls.SetValue(COL.RENT_CON_ORG_CODE, "RENT_CON_ORG_CODE")
   Call cls.SetValue(COL.RENT_CON_ORG_NAME, "RENT_CON_ORG_NAME")
   Call cls.SetValue(COL.FLAG_RENT_CON, "FLAG_RENT_CON")
   Call cls.SetValue(COL.FLAG_HOLIDAY, "FLAG_HOLIDAY")
   Call cls.SetValue(COL.FLAG_WORK, "FLAG_WORK")
   Call cls.SetValue(COL.MAX_HOUR, "MIN_HOUR")
   Call cls.SetValue(COL.MAX_HOUR, "MAX_HOUR")
   Call cls.SetValue(COL.DRIVER_NAME, "DRIVER_NAME")
   Call cls.SetValue(COL.DRIVER_POS, "DRIVER_POS")
   Call cls.SetValue(COL.FLAG_REPORT, "FLAG_REPORT")
   Call cls.SetValue(COL.FLAG_READY_USE, "FLAG_READY_USE")
   Call cls.SetValue(COL.NOT_READY_CAUSE, "NOT_READY_CAUSE")
   Call cls.SetValue(COL.REPL_DOH_ID, "REPL_DOH_ID")
   Call cls.SetValue(COL.ROAD_NO, "ROAD_NO")
   Call cls.SetValue(COL.ROAD_KM, "ROAD_KM")
   Call cls.SetValue(COL.METER_STATUS, "METER_STATUS")
   Call cls.SetValue(COL.METER_END_OF_DAY, "METER_END_OF_DAY")
   Call cls.SetValue(COL.WORK_W, "WORK_W")
   Call cls.SetValue(COL.WORK_C, "WORK_C")
   Call cls.SetValue(COL.WORK_M, "WORK_M")
   Call cls.SetValue(COL.WORK_V, "WORK_V")
   Call cls.SetValue(COL.WORK_O, "WORK_O")
   Call cls.SetValue(COL.WORK_F, "WORK_F")
   Call cls.SetValue(COL.WORK_R, "WORK_R")
   Call cls.SetValue(COL.WORK_S, "WORK_S")
   Call cls.SetValue(COL.WORK_N, "WORK_N")
   Call cls.SetValue(COL.WORK_U, "WORK_U")
   'If gEC1WorkYFlag Then
   '   Call cls.SetValue(COL.WORK_Y, "WORK_Y")
   'End If
   Call cls.SetValue(COL.WORK_Y, "WORK_Y")
   
   Call cls.SetValue(COL.cause, "CAUSE")
   Call cls.SetValue(COL.OTHER_ORG_CODE, "OTHER_ORG_CODE")
   Call cls.SetValue(COL.OIL_TYPE, "OIL_TYPE")
   Call cls.SetValue(COL.OIL_NAME, "OIL_NAME")
   Call cls.SetValue(COL.OIL_AMOUNT, "OIL_AMOUNT")
   Call cls.SetValue(COL.RENT_ID, "RENT_ID")
   Call cls.SetValue(COL.RENT_TYPE, "RENT_TYPE")
   Call cls.SetValue(COL.RENT_DOC_NO, "RENT_DOC_NO")
   Call cls.SetValue(COL.RENT_DOC_DATE, "RENT_DOC_DATE")
   Call cls.SetValue(COL.INSTAL_NO, "INSTAL_NO")
   Call cls.SetValue(COL.EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(COL.EQ_SET_TYPE_NAME, "EQ_SET_TYPE_NAME")
   Call cls.SetValue(COL.Remark, "REMARK")
   Call cls.SetValue(COL.Create_User, "CREATE_USER")
   Call cls.SetValue(COL.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.Update_User, "UPDATE_USER")
   Call cls.SetValue(COL.UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(COL.TRANS_TO_ORG_ID, "TRANS_TO_ORG_ID")
   mCArray.Clear
   dupDocDate = 0
   For i = 0 To lngRowCount - 1
      
      ReDim pData(COL.COL_COUNT - 1) As String
      pData(COL.DOC_DATE) = cls.GetValue(COL.DOC_DATE)
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.ORG_CODE) = cls.GetValue(COL.ORG_CODE)
      pData(COL.ORG_NAME) = cls.GetValue(COL.ORG_NAME)
      pData(COL.OWN_ORG_ID) = cls.GetValue(COL.OWN_ORG_ID)
      pData(COL.OWN_ORG_CODE) = cls.GetValue(COL.OWN_ORG_CODE)
      pData(COL.OWN_ORG_NAME) = cls.GetValue(COL.OWN_ORG_NAME)
      pData(COL.RENT_CON_ORG_ID) = cls.GetValue(COL.RENT_CON_ORG_ID)
      pData(COL.RENT_CON_ORG_CODE) = cls.GetValue(COL.RENT_CON_ORG_CODE)
      pData(COL.RENT_CON_ORG_NAME) = cls.GetValue(COL.RENT_CON_ORG_NAME)
      pData(COL.FLAG_RENT_CON) = cls.GetValue(COL.FLAG_RENT_CON)
      pData(COL.FLAG_HOLIDAY) = cls.GetValue(COL.FLAG_HOLIDAY)
      pData(COL.FLAG_WORK) = cls.GetValue(COL.FLAG_WORK)
      pData(COL.MIN_HOUR) = cls.GetValue(COL.MIN_HOUR)
      pData(COL.MAX_HOUR) = cls.GetValue(COL.MAX_HOUR)
      pData(COL.DRIVER_NAME) = cls.GetValue(COL.DRIVER_NAME)
      pData(COL.DRIVER_POS) = cls.GetValue(COL.DRIVER_POS)
      pData(COL.FLAG_REPORT) = cls.GetValue(COL.FLAG_REPORT)
      pData(COL.FLAG_READY_USE) = cls.GetValue(COL.FLAG_READY_USE)
      pData(COL.NOT_READY_CAUSE) = cls.GetValue(COL.NOT_READY_CAUSE)
      pData(COL.REPL_DOH_ID) = cls.GetValue(COL.REPL_DOH_ID)
      pData(COL.ROAD_NO) = cls.GetValue(COL.ROAD_NO)
      pData(COL.ROAD_KM) = cls.GetValue(COL.ROAD_KM)
      pData(COL.METER_STATUS) = cls.GetValue(COL.METER_STATUS)
      pData(COL.METER_END_OF_DAY) = Format_Number(cls.GetValue(COL.METER_END_OF_DAY), 0)
      pData(COL.WORK_W) = cls.GetValue(COL.WORK_W)
      pData(COL.WORK_C) = cls.GetValue(COL.WORK_C)
      pData(COL.WORK_M) = cls.GetValue(COL.WORK_M)
      pData(COL.WORK_V) = cls.GetValue(COL.WORK_V)
      pData(COL.WORK_O) = cls.GetValue(COL.WORK_O)
      pData(COL.WORK_F) = cls.GetValue(COL.WORK_F)
      pData(COL.WORK_R) = cls.GetValue(COL.WORK_R)
      pData(COL.WORK_S) = cls.GetValue(COL.WORK_S)
      pData(COL.WORK_N) = cls.GetValue(COL.WORK_N)
      pData(COL.WORK_U) = cls.GetValue(COL.WORK_U)
      'If gEC1WorkYFlag Then
      '   pData(COL.WORK_Y) = cls.GetValue(COL.WORK_Y)
      'End If
      pData(COL.WORK_Y) = cls.GetValue(COL.WORK_Y)
      
      pData(COL.cause) = cls.GetValue(COL.cause)
      pData(COL.OTHER_ORG_CODE) = cls.GetValue(COL.OTHER_ORG_CODE)
      pData(COL.OIL_TYPE) = cls.GetValue(COL.OIL_TYPE)
      pData(COL.OIL_NAME) = cls.GetValue(COL.OIL_NAME)
      pData(COL.OIL_AMOUNT) = cls.GetValue(COL.OIL_AMOUNT)
      pData(COL.RENT_ID) = cls.GetValue(COL.RENT_ID)
      pData(COL.RENT_TYPE) = cls.GetValue(COL.RENT_TYPE)
      pData(COL.RENT_DOC_NO) = cls.GetValue(COL.RENT_DOC_NO)
      pData(COL.RENT_DOC_DATE) = ThaiDate(cls.GetValue(COL.RENT_DOC_DATE))
      pData(COL.FLAG_RENT_CON) = ""
      pData(COL.INSTAL_NO) = cls.GetValue(COL.INSTAL_NO)
      If pData(COL.RENT_TYPE) = "M" Then
         pData(COL.USE_DOC_NO) = pData(COL.RENT_DOC_NO)
         pData(COL.USE_DOC_DATE) = pData(COL.RENT_DOC_DATE)
         pData(COL.RENT_DOC_NO) = ""
         pData(COL.RENT_DOC_DATE) = ""
      End If
      
      If pData(COL.RENT_TYPE) <> "" Then
         If pData(COL.RENT_TYPE) = "R" Then
            pData(COL.FLAG_RENT_CON) = "มีสัญญาเช่า"
            
         ElseIf pData(COL.RENT_TYPE) = "M" Then
            pData(COL.FLAG_RENT_CON) = "มีสัญญาขอใช้"
            
         End If
      Else

            pData(COL.FLAG_RENT_CON) = Flag_Conname_N
            pData(COL.INSTAL_NO) = ""
      End If
      
      pData(COL.EQ_SET_TYPE_CODE) = cls.GetValue(COL.EQ_SET_TYPE_CODE)
      pData(COL.EQ_SET_TYPE_NAME) = cls.GetValue(COL.EQ_SET_TYPE_NAME)
      pData(COL.Remark) = cls.GetValue(COL.Remark)
      pData(COL.Create_User) = cls.GetValue(COL.Create_User)
      pData(COL.CREATE_DATETIME) = cls.GetValue(COL.CREATE_DATETIME)
      pData(COL.Update_User) = cls.GetValue(COL.Update_User)
      pData(COL.UPDATE_DATETIME) = cls.GetValue(COL.UPDATE_DATETIME)
      pData(COL.DOC_DATE) = ThaiDate(pData(COL.DOC_DATE))
      sStatus = pData(COL.FLAG_HOLIDAY)
      Select Case sStatus
         Case gSTATUS_OK
            pData(COL.FLAG_HOLIDAY) = Check_True
         Case gSTATUS_CANCEL
            pData(COL.FLAG_HOLIDAY) = Check_False
      End Select
      
      Select Case pData(COL.FLAG_REPORT)
         Case gSTATUS_OK
            pData(COL.FLAG_REPORT_DESC) = Check_False
         Case gSTATUS_CANCEL
            pData(COL.FLAG_REPORT_DESC) = Check_True
         Case Else
            pData(COL.FLAG_REPORT_DESC) = Check_True
      End Select
      
      
      Select Case pData(COL.FLAG_READY_USE)
         Case gSTATUS_OK
            pData(COL.FLAG_READY_USE_DESC) = "พร้อมใช้"
         Case gSTATUS_CANCEL
            pData(COL.FLAG_READY_USE_DESC) = "ไม่พร้อมใช้"
      End Select

      mFlag_Con = pData(COL.FLAG_RENT_CON)
      


      If pData(COL.OIL_AMOUNT) <> "" Then
         pData(COL.OIL_AMOUNT) = Format_Number(pData(COL.OIL_AMOUNT), 0, True)
      End If
      
      pData(COL.CREATE_DATETIME) = UserDateToThai(pData(COL.CREATE_DATETIME))
      pData(COL.UPDATE_DATETIME) = UserDateToThai(pData(COL.UPDATE_DATETIME))
      pData(COL.TRANS_TO_ORG_ID) = cls.GetValue(COL.TRANS_TO_ORG_ID)
      
      
      
      If (pData(COL.TRANS_TO_ORG_ID) = gUser.ORG_ID Or pData(COL.ORG_ID) = gUser.ORG_ID) Then
         pData(COL.EDIT_FLAG) = "Y"
      Else
         pData(COL.EDIT_FLAG) = "N"
      End If
         
      If pData(COL.DOC_DATE) = mCArray(i - dupDocDate, COL.DOC_DATE) Then
         If (mCArray(i, COL.USE_DOC_NO) = "" And mCArray(i - dupDocDate, COL.RENT_DOC_NO) = "") And (pData(COL.USE_DOC_NO) <> "" Or pData(COL.RENT_DOC_NO) <> "") Then
            Call mCArray.Remove(i - dupDocDate)
            mCArray.Add pData
         ElseIf mCArray(i - dupDocDate, COL.USE_DOC_NO) <> "" And mCArray(i - dupDocDate, COL.RENT_DOC_NO) <> "" Then
            Call mCArray.Remove(i - dupDocDate)
            mCArray.Add pData
         End If
         dupDocDate = dupDocDate + 1
      Else
         mCArray.Add pData
      End If
      
      
   Next i

   mCGridEX.Rebind
   'mCGridEx.RefreshRowIndex (i)
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & RowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If

   LoadData = True


         
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub optUse_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If optUse(1).value Then
      cboReason.Enabled = True
   Else
      cboReason.Enabled = False
      cboReason.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optUse_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbTab_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim iX As Integer
   
   For iX = 0 To 1
      FrameTab(iX).Visible = CBool(iX = Index)
   Next
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_C_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_C.Text) = "" Then txt_C.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_C_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_C_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_C)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_C_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_C_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_C.Text) = "" Then txt_C.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_C.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน C"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      
      mLock.UnlockUI: If txt_C.Enabled Then Call stbTab.Click_Tab(0): txt_C.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_C_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_F_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_F.Text) = "" Then txt_F.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_F_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_F_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_F)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_F_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_F_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_F.Text) = "" Then txt_F.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_F.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน F"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_F.Enabled Then Call stbTab.Click_Tab(0): txt_F.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_F_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_M_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_M.Text) = "" Then txt_M.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_M_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_M_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_M)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_M_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_M_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_M.Text) = "" Then txt_M.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_M.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน M"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_M.Enabled Then Call stbTab.Click_Tab(0): txt_M.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_M_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_N_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_N.Text) = "" Then txt_N.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_N_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_N_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_N)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_N_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_N_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_N.Text) = "" Then txt_N.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_N.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน N"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_N.Enabled Then Call stbTab.Click_Tab(0): txt_N.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_N_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_O_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_O.Text) = "" Then txt_O.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_O_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_O_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_O)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_O_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_O_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_O.Text) = "" Then txt_O.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_O.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน O"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_O.Enabled Then Call stbTab.Click_Tab(0): txt_O.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_O_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_R_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_R.Text) = "" Then txt_R.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_R_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_R_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_R)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_R_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_R_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_R.Text) = "" Then txt_R.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_R.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน R"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_R.Enabled Then Call stbTab.Click_Tab(0): txt_R.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_R_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_S_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_S.Text) = "" Then txt_S.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_S_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txt_S_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_S)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_S_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_S_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_S.Text) = "" Then txt_S.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_S.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน S"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_S.Enabled Then Call stbTab.Click_Tab(0): txt_S.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_S_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_U_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_U.Text) = "" Then txt_U.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_U_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_U_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_U)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_U_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_U_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_U.Text) = "" Then txt_U.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_U.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน U"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_U.Enabled Then Call stbTab.Click_Tab(0): txt_U.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_U_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_Y_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_Y.Text) = "" Then txt_Y.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_Y_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_Y_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_Y)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_Y_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_Y_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_Y.Text) = "" Then txt_Y.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_Y.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน Y"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_Y.Enabled Then Call stbTab.Click_Tab(0): txt_Y.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_Y_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_V_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_V.Text) = "" Then txt_V.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_V_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_V_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_V)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_V_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_V_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_V.Text) = "" Then txt_V.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_V.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน V"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_V.Enabled Then Call stbTab.Click_Tab(0): txt_V.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_V_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_W_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_W.Text) = "" Then txt_W.Text = "0": GoTo BEFORE_EXIT
   Call Calculate_Hour
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_W_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_W_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_W)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_W_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txt_W_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Initial Then GoTo BEFORE_EXIT
   If Trim$(txt_W.Text) = "" Then txt_W.Text = "0": GoTo BEFORE_EXIT
   If Not IsNumeric(Trim$(txt_W.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ชั่วโมงปฏิบัติงาน W"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txt_W.Enabled Then Call stbTab.Click_Tab(0): txt_W.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call Calculate_Hour


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_W_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCause_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCause)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCause_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtKilometer_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtKilometer)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtKilometer_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtMeter_EOD_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMeter_EOD)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMeter_EOD_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtOld_amount_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtOld_amount)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOld_amount_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOld_amount_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmp_oilAmount As String
'New By Taweewat

   If Trim$(txtOld_amount.Text) = "" Then GoTo BEFORE_EXIT
      If Trim$(txtOld_amount.Text) <> "" Then
         tmp_oilAmount = Format_Number(Trim$(txtOld_amount.Text), 0, True)
         If Len(tmp_oilAmount) > 6 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนลิตร", " [ตัวเลขทศ 5 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Call stbTab.Click_Tab(0): txtOld_amount.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Not IsNumeric(txtOld_amount.Text) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนลิตร", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Call stbTab.Click_Tab(0): txtOld_amount.SetFocus
            GoTo BEFORE_EXIT
         End If
         txtOld_amount.Text = Format_Number(Trim$(txtOld_amount.Text), 0, True)
      Else
         txtOld_amount.Text = ""
      End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOld_amount_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOld_name_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtOld_name)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOld_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtOther_Org_Code_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtOther_Org_Code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOther_Org_Code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtOther_Org_Code_LostFocus()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If txt_O.Text = "0" Or txt_O.Text = "" Then
'      txtOther_Org_Code.Text = ""
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtOther_Org_Code_LostFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRemark)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRoad_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRoad_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRoad_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Calculate_Hour()
On Error GoTo ErrHandle
Dim lResult As Long: lResult = 0


   If iMode = Initial Then GoTo BEFORE_EXIT
   lResult = val(txt_W.Text) + val(txt_C.Text) + val(txt_M.Text) + val(txt_V.Text) _
             + val(txt_O.Text) + val(txt_F.Text) + val(txt_R.Text) + val(txt_S.Text) _
             + val(txt_N.Text) + val(txt_U.Text) + val(txt_Y.Text)

   txtCal_Hour.Text = Format_Number(lResult, 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Hour")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not Validate_Date(mskDate.Text, True, , "วันที่", , False) Then
      mLock.UnlockUI: If mskDate.Enabled Then Call stbTab.Click_Tab(0): mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date_MaskEd(mskDate, Label7.Caption, True) Then
      mLock.UnlockUI: If mskDate.Enabled Then Call stbTab.Click_Tab(0): mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(chkReport.value) = 1 Or val(chkReport.value) = -1 Then
      If Not optUse(0).value And Not optUse(1).value Then
         Call GetResMsg(0, GetMsg(Missing_Data, "พร้อมใช้/ไม่พร้อมใช้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If chkReport.Enabled Then Call stbTab.Click_Tab(0): chkReport.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If optUse(1).value And cboReason.Text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "สาเหตุที่ไม่พร้อมใช้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If cboReason.Enabled Then Call stbTab.Click_Tab(0): cboReason.SetFocus
         GoTo BEFORE_EXIT
      End If
      
   End If
   
   If optMeter(0).value = True Then
      
      If Trim$(txtMeter_EOD.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, Label21.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If txtMeter_EOD.Enabled Then Call stbTab.Click_Tab(0): txtMeter_EOD.SetFocus
            GoTo BEFORE_EXIT
      End If
      If Trim$(txtMeter_EOD.Text) <> "" Then
         If Not IsNumeric(Trim$(txtMeter_EOD.Text)) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, Label21.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If txtMeter_EOD.Enabled Then Call stbTab.Click_Tab(0): txtMeter_EOD.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
'      If Trim$(txtMeter_EOD.Text) = "0" Then
'            Call GetResMsg(0, GetMsg(Missing_Data, Label21.Caption & " ให้มากกว่า 0 หน่วย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI: If txtMeter_EOD.Enabled Then Call stbTab.Click_Tab(0): txtMeter_EOD.SetFocus
'            GoTo BEFORE_EXIT
'      End If
   End If
   
   If chkoil.value = Check_True Then
      If opt3.value = True Then
         If Trim$(txtOld_name.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblType_oil.Caption & "เนื่องจากเป็นชนิดอื่น ๆ ต้องระบุชนิด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            fraoil.Visible = True
            mLock.UnlockUI: If txtOld_name.Enabled Then Call stbTab.Click_Tab(0): txtOld_name.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      If Trim$(txtOld_amount.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, Label32.Caption & "เพราะเลือกแบบเติมน้ำมันเชื้อเพลิง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         fraoil.Visible = True
         mLock.UnlockUI: If txtOld_amount.Enabled Then Call stbTab.Click_Tab(0): txtOld_amount.SetFocus
         GoTo BEFORE_EXIT
      End If

   End If
   If Trim$(txtOld_amount.Text) <> "" Then
      If Not IsNumeric(Trim$(txtOld_amount.Text)) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label32.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         chkoil.value = Check_True
         fraoil.Visible = True
         mLock.UnlockUI: If txtOld_amount.Enabled Then Call stbTab.Click_Tab(0): txtOld_amount.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Trim$(txtOld_amount.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, Label32.Caption & " ในการเติมน้ำมันเชื้อเพลิงต้องมากกว่า 0 ลิตร"), , vbCritical, MSG_TITLE_CRITICAL)
         chkoil.value = Check_True
         fraoil.Visible = True
         mLock.UnlockUI: If txtOld_amount.Enabled Then Call stbTab.Click_Tab(0): txtOld_amount.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

'   If Trim$(txt_O.Text) <> 0 Then
'      If Trim$(txtOther_Org_Code.Text) = "" Then
'         Call GetResMsg(0, GetMsg(Missing_Data, Label24.Caption & "เนื่องจากมีการปฏิบัติงานอื่น ๆ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI: If txtOther_Org_Code.Enabled Then Call stbTab.Click_Tab(0): txtOther_Org_Code.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   ElseIf Trim$(txt_O.Text) = 0 Or Trim$(txt_O.Text) = "" Then
'         txtOther_Org_Code.Text = ""
'   End If


   If Trim$(txt_S.Text) <> 0 And val(chkHoliday) <> 0 Then
      If MsgBox("ต้องการบันทึกชั่วโมงรองานในวันหยุดใช่หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   ElseIf Trim$(txt_S.Text) = 0 Or Trim$(txt_S.Text) = "" Then
         txtCause.Text = ""
   End If
   
   If chkHoliday.value = False Then
      If val(Trim$(txtCal_Hour.Text)) < C_HOURPERDAY Then
         Call MsgBox(GetMsg(Invalid_Cal_Hour7, Label10.Caption), vbCritical, MSG_TITLE_CRITICAL)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtCal_Hour.Text) > 24 Then
      Call GetResMsg(0, GetMsg(Invalid_Cal_Hour24, Label10.Caption), , vbCritical, MSG_TITLE_CRITICAL)
      mLock.UnlockUI: If txt_W.Enabled Then Call stbTab.Click_Tab(0): txt_W.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InsertData(Optional CONFIRM_REPAIR_FLAG As String = "N") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim pMsgUpdateCalRent As String
InsertData = False
   
   pSASD = gSASc.SASDAlloc
   If Not Input_AddVarData(pSASD, CONFIRM_REPAIR_FLAG) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_InsEC1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")

   If pCode = RET_ERROR_CUSTOM Then
      If gSASc.SASDGetValue(rcode, "CONFIRM_REPAIR_FLAG") <> "" Then
          If MsgBox(pMsgDetail, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
          Call CallSASDFree(gSASc, pSASD, rcode)
          Call InsertData("Y")
      End If
   ElseIf pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "DOC_DATE") > 0 Then
         If mskDate.Enabled Then Call stbTab.Click_Tab(0): mskDate.SetFocus
      End If
   End If

   pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function Input_AddVarData(ByVal pSASD As Long, CONFIRM_REPAIR_FLAG As String) As Boolean
On Error GoTo ErrHandle
Dim sOrg_ID As String: Dim sUSER_NAME As String: Dim sDOC_DATE As String
Dim IN_YEAR As String: Dim sDOH_ID As String: Dim sFLAG_HOLIDAY As String
Dim sEMPLOYEE_NAME As String: Dim sROAD_NO As String: Dim sROAD_KM As String
Dim sWORK_W As String: Dim sWORK_C As String: Dim sWORK_M As String
Dim sWORK_V As String: Dim sWORK_O As String: Dim sWORK_F As String
Dim sWORK_R As String: Dim sWORK_S As String: Dim sOrg_name As String
Dim sCause As String: Dim sREMARK As String
Dim sMETER_STATUS As String: Dim sMETER_END_OF_DAY As String: Dim sOIL_TYPE As String
Dim sOIL_NAME As String: Dim sOIL_AMOUNT As String: Dim sOTHER_ORG_CODE As String
Dim sFLAG_WORK As String: Dim sFLAG_RENT_CON  As String: Dim sRENT_CON_ORG_ID As String
Dim sMonth As String: Dim sDriverPos As String: Dim sDriverName As String
Dim sFlagReport As String: Dim sFlagReadyToUse As String: Dim sNotReadyCause As String
Dim sReplDohId As String: Dim sWorkN As String: Dim sWOrkU As String: Dim sWorkY As String: Dim sTotalWork As String
Dim iWork_W As Integer: Dim iWork_C As Integer: Dim iWork_M As Integer: Dim iWork_V As Integer: Dim iWork_O As Integer: Dim iWork_All As Integer


   Input_AddVarData = False
   
   
   If iMode = edit Then
   
   
   Select Case mCArray(GridEX1.RowIndex(GridEX1.row), COL.FLAG_RENT_CON)
      Case Flag_Conname_Y
         sFLAG_RENT_CON = gSTATUS_OK
      Case Flag_Conname_N
         sFLAG_RENT_CON = gSTATUS_CANCEL
   End Select

      
      sRENT_CON_ORG_ID = mCArray(GridEX1.RowIndex(GridEX1.row), COL.RENT_CON_ORG_ID)
   End If
   
   Call GetIndexOfCboMonth(cboMonth, sMonth)
   sDriverPos = Trim$(txtEmpPos.Text)
   sDriverName = Trim$(cboEmp_name.Text)
   
   Select Case chkReport.value
   Case Check_True
      sFlagReport = gSTATUS_CANCEL
   Case Check_False
      sFlagReport = gSTATUS_OK
   End Select
'   If val(chkReport.value) = 0 Then
'      sFlagReport = gSTATUS_OK
'   Else
'      sFlagReport = gSTATUS_CANCEL
'   End If
   
   If optUse(0).value Then
      sFlagReadyToUse = gSTATUS_OK
   ElseIf optUse(1).value Then
      sFlagReadyToUse = gSTATUS_CANCEL
   Else
      sFlagReadyToUse = ""
   End If
   sNotReadyCause = Trim$(cboReason.Text)
 

   sDOC_DATE = DateDMY2YMD(mskDate.Text)
   IN_YEAR = Trim$(txtYear.Text)
   sDOH_ID = Trim$(mDOH_ID)

   Select Case chkHoliday.value
      Case Check_True
         sFLAG_HOLIDAY = gSTATUS_OK
       Case Check_False
         sFLAG_HOLIDAY = gSTATUS_CANCEL
   End Select

   sEMPLOYEE_NAME = ""
   sROAD_NO = ""
   sROAD_KM = ""
   If Trim$(cboEmp_name.Text) <> "" Then sEMPLOYEE_NAME = Trim$(cboEmp_name.Text)
   If Trim$(txtRoad_no.Text) <> "" Then sROAD_NO = Trim$(txtRoad_no.Text)
   If Trim$(txtKilometer.Text) <> "" Then sROAD_KM = Trim$(txtKilometer.Text)
   
   sWORK_W = val(Trim$(txt_W.Text))
   sWORK_C = val(Trim$(txt_C.Text))
   sWORK_M = val(Trim$(txt_M.Text))
   sWORK_V = val(Trim$(txt_V.Text))
   sWORK_O = val(Trim$(txt_O.Text))
   sWORK_F = val(Trim$(txt_F.Text))
   sWORK_R = val(Trim$(txt_R.Text))
   sWORK_S = val(Trim$(txt_S.Text))
   sWorkN = val(Trim$(txt_N.Text))
   sWOrkU = val(Trim$(txt_U.Text))
   sWorkY = val(Trim$(txt_Y.Text))
   sTotalWork = Trim$(txtCal_Hour.Text)
   
   iWork_W = Int(IIf(Len(sWORK_W) = 0, "0", sWORK_W))
   iWork_C = Int(IIf(Len(sWORK_C) = 0, "0", sWORK_C))
   iWork_M = Int(IIf(Len(sWORK_M) = 0, "0", sWORK_M))
   iWork_V = Int(IIf(Len(sWORK_V) = 0, "0", sWORK_V))
   iWork_O = Int(IIf(Len(sWORK_O) = 0, "0", sWORK_O))
   iWork_All = iWork_W + iWork_C + iWork_M + iWork_V + iWork_O
   If iWork_All > 0 Then
      sFLAG_WORK = gSTATUS_OK
   Else
      sFLAG_WORK = gSTATUS_CANCEL
   End If

   sCause = ""
   sREMARK = ""
   If Trim$(txtCause.Text) <> "" Then sCause = Trim$(txtCause.Text)
   If Trim$(txtRemark.Text) <> "" Then sREMARK = Trim$(txtRemark.Text)
   
   If optMeter(0).value Then sMETER_STATUS = gSTATUS_OK
   If optMeter(1).value Then sMETER_STATUS = gSTATUS_CANCEL

   sMETER_END_OF_DAY = "0" 'M
   If Trim$(txtMeter_EOD.Text) <> "" Then sMETER_END_OF_DAY = Trim$(txtMeter_EOD.Text)

   If opt1.value Then sOIL_TYPE = Type_Benzine
   If opt2.value Then sOIL_TYPE = Type_Diesel
   If opt3.value Then sOIL_TYPE = Type_Other

   sOIL_NAME = ""
   sOIL_AMOUNT = ""
   sOTHER_ORG_CODE = ""
   If Trim$(txtOld_name.Text) <> "" Then sOIL_NAME = Trim$(txtOld_name.Text)
   If Trim$(txtOld_amount.Text) <> "" Then sOIL_AMOUNT = Format_Number(Trim$(txtOld_amount.Text), 0, False)
   If Trim$(txtOther_Org_Code.Text) <> "" Then sOTHER_ORG_CODE = Trim$(txtOther_Org_Code.Text)


   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If iMode = edit Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_RENT_CON", sFLAG_RENT_CON) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "RENT_CON_ORG_ID", sRENT_CON_ORG_ID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "CONFIRM_REPAIR_FLAG", CONFIRM_REPAIR_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MONTH", sMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRIVER_NAME", sDriverName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRIVER_POS", sDriverPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_REPORT", sFlagReport) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_READY_USE", sFlagReadyToUse) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "NOT_READY_CAUSE", sNotReadyCause) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_N", sWorkN) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_U", sWOrkU) Then GoTo BEFORE_EXIT
   'If gEC1WorkYFlag Then
   '   If Not SASDAddVar(gSASc, pSASD, "WORK_Y", sWorkY) Then GoTo BEFORE_EXIT
   'End If
   If Not SASDAddVar(gSASc, pSASD, "WORK_Y", sWorkY) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "TOTAL_WORK", sTotalWork) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "IN_YEAR", IN_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_HOLIDAY", sFLAG_HOLIDAY) Then GoTo BEFORE_EXIT
   If Trim$(sEMPLOYEE_NAME) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EMPLOYEE_NAME", sEMPLOYEE_NAME) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sROAD_NO) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ROAD_NO", sROAD_NO) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sROAD_KM) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ROAD_KM", sROAD_KM) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "WORK_W", sWORK_W) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_C", sWORK_C) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_M", sWORK_M) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_V", sWORK_V) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_O", sWORK_O) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_F", sWORK_F) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_R", sWORK_R) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_S", sWORK_S) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_WORK", sFLAG_WORK) Then GoTo BEFORE_EXIT
   If Trim$(sCause) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CAUSE", sCause) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sREMARK) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "METER_STATUS", sMETER_STATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "METER_END_OF_DAY", sMETER_END_OF_DAY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "OIL_TYPE", sOIL_TYPE) Then GoTo BEFORE_EXIT
   If Trim$(sOIL_NAME) <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "OIL_NAME", sOIL_NAME) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sOIL_AMOUNT) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "OIL_AMOUNT", sOIL_AMOUNT) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sOTHER_ORG_CODE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "OTHER_ORG_CODE", sOTHER_ORG_CODE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
  
   
   If Not SASDAddVar(gSASc, pSASD, "MONTH", sMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRIVER_NAME", sDriverName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DRIVER_POS", sDriverPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_REPORT", sFlagReport) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_READY_USE", sFlagReadyToUse) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "NOT_READY_CAUSE", sNotReadyCause) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "WORK_N", sWorkN) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WORK_U", sWOrkU) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TOTAL_WORK", sTotalWork) Then GoTo BEFORE_EXIT



   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   Input_AddVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_UpdVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_UpdVarData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sRow As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MyDeleteClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String
Dim sRow As Long

   MyDeleteClick = False
   sRow = GridEX1.row
   sDetail = "บันทึกการปฏิบัติงาน  ของเครื่องจักร - ยานพาหนะ"
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   If Not DeleteData Then GoTo BEFORE_EXIT
   Call StoreOld(False)
   
   If GridEX1.ItemCount <> 0 Then
      Call GridEx1_RowColChange(1, 1)
   Else
      cmdUpdateMeter.Enabled = False
      cmdSavePeriod.Enabled = False
      cmdConDetail.Enabled = False
      cmdUse.Enabled = False
   End If
   
'   GridEX1.row = mCArray.ItemCount
   GridEX1.row = sRow
   Call FocusGrid
   
   MyDeleteClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim i As Long
Dim sDOC_DATE As String: Dim sBUDGET_YEAR As String: Dim sDOH_ID As String
Dim pMsgUpdateCalRent As String

   DeleteData = False
   
   sDOC_DATE = DateDMY2YMD(mskDate.Text)
   sBUDGET_YEAR = GetBudgetYear(mskDate.Text)
   sDOH_ID = Trim$(mDOH_ID)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_DelEC1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData(Optional CONFIRM_REPAIR_FLAG As String = "N") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
UpdateData = False

Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim pMsgUpdateCalRent As String

   pSASD = gSASc.SASDAlloc
   
   If Not Input_AddVarData(pSASD, CONFIRM_REPAIR_FLAG) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_UpdEC1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")

   If pCode = RET_ERROR_CUSTOM Then
      If gSASc.SASDGetValue(rcode, "CONFIRM_REPAIR_FLAG") <> "" Then
          If MsgBox(pMsgDetail, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
          Call CallSASDFree(gSASc, pSASD, rcode)
          Call UpdateData("Y")
      End If
   End If

   pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
Private Sub Set_TabMenu()
On Error GoTo ErrHandle
   Dim iX As Integer
   
   With stbTab
      Call .AddMenu("บันทึกการปฏิบัติงาน")
      Call .AddMenu("รายละเอียดเครื่องจักรกล")
      Call .Click_Tab(0)
      .ShowMenu
   End With
     
   
   For iX = 0 To 1
      FrameTab(iX).Left = 120
      FrameTab(iX).top = 3315
      FrameTab(iX).Width = 11490
      FrameTab(iX).Height = 3405
      FrameTab(iX).BackColor = COLOR_TAB_PANEL
      FrameTab(iX).Visible = False
   Next
   FrameTab(0).Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub setTab()
On Error GoTo ErrHandle
   stbTab.DrawImage

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   Err.Raise gErrhandler.LastErrNo, "setTab", gErrhandler.LastErrMsg
End Sub


Private Function Validate_Search() As Boolean
On Error GoTo ErrHandle
Validate_Search = False
     
   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   If mDOH_ID = "" Then
      If Not CheckKeyDown_Permission(cmdDoh_id.tag, 13) Then GoTo BEFORE_EXIT
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปี", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbTab.Click_Tab(0): txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtYear.Text)) <> 4 And Not IsNumeric(txtYear.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbTab.Click_Tab(0): txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbTab.Click_Tab(0): cboMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData_Doh
Validate_Search = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Search")
   Err.Raise gErrhandler.LastErrNo, "Validate_Search", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If iMode = Ready Then
'      Call ClearField_NonClear_MskDoh_no
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call ClearField_NonClear_MskDoh_no
      mLock.UnlockUI
      Call stbTab.Click_Tab(0)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetData(Optional ShowDataNotFound As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim errcode As Long

   If Not LoadData(errcode, ShowDataNotFound) Then
      If errcode <> RET_DATA_NOT_FOUND Then GoTo BEFORE_EXIT
      Call ClearField_NonClear_mDOH_ID
      'iMode = Ready
      iMode = Initial
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
      Call SetButton_Add
      GoTo BEFORE_EXIT
   End If
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function
Private Function LoadCboReason()
On Error GoTo ErrHandle
  Call InitComboEQStatus(cboReason, SCREEN_ID & "-" & gCurrBudgetEquipType)
  cboReason.Text = ""
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboReason")
   Err.Raise gErrhandler.LastErrNo, "LoadCboReason", gErrhandler.LastErrMsg
End Function

