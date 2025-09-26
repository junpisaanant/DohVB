VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS854 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7965
   ClientLeft      =   135
   ClientTop       =   1845
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   7965
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   90
      TabIndex        =   86
      Top             =   6660
      Width           =   11445
      Begin VB.CommandButton cmdPrintMin 
         Caption         =   "พิมพ์บัญชีประเมินราคาขั้นต่ำ"
         Height          =   375
         Left            =   5220
         TabIndex        =   78
         Top             =   45
         Width           =   2145
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   60
         TabIndex        =   74
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์ใบแนบ"
         Height          =   375
         Left            =   7440
         TabIndex        =   79
         Top             =   45
         Width           =   1110
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1320
         TabIndex        =   75
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2520
         TabIndex        =   76
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   80
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3750
         TabIndex        =   77
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   82
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   81
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   90
      TabIndex        =   83
      Top             =   -45
      Width           =   11580
      Begin VB.Frame frmGov 
         BackColor       =   &H00F6CB8E&
         Height          =   4665
         Left            =   60
         TabIndex        =   134
         Top             =   1500
         Visible         =   0   'False
         Width           =   11415
         Begin VB.Frame Frame6 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ผู้ซื้อ"
            Height          =   1335
            Left            =   90
            TabIndex        =   135
            Top             =   2010
            Width           =   11235
            Begin VB.ComboBox cboConPrv 
               Height          =   315
               Left            =   9165
               TabIndex        =   56
               Top             =   540
               Width           =   1905
            End
            Begin EMS.SmartTextBox txtResualt 
               Height          =   315
               Left            =   1425
               TabIndex        =   50
               Top             =   180
               Width           =   2940
               _ExtentX        =   5186
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   100
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "นายมานพ วงศ์ทังสิริ"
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
            Begin EMS.SmartTextBox txtAddNo 
               Height          =   315
               Left            =   5445
               TabIndex        =   51
               Top             =   180
               Width           =   1800
               _ExtentX        =   3175
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   20
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "79"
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
            Begin EMS.SmartTextBox txtMoo 
               Height          =   315
               Left            =   7830
               TabIndex        =   52
               Top             =   180
               Width           =   660
               _ExtentX        =   1164
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   10
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "1"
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
            Begin EMS.SmartTextBox txtRoad 
               Height          =   315
               Left            =   9165
               TabIndex        =   53
               Top             =   180
               Width           =   1890
               _ExtentX        =   3334
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   60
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
            Begin EMS.SmartTextBox txtTumbon 
               Height          =   315
               Left            =   1425
               TabIndex        =   54
               Top             =   540
               Width           =   2940
               _ExtentX        =   5186
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   50
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ฝั่งแดง"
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
            Begin EMS.SmartTextBox txtDistinct 
               Height          =   315
               Left            =   5445
               TabIndex        =   55
               Top             =   540
               Width           =   1800
               _ExtentX        =   3175
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   50
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ธาตุพนม"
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
            Begin EMS.SmartTextBox txtSendPrice 
               Height          =   315
               Left            =   1425
               TabIndex        =   57
               Top             =   900
               Width           =   1695
               _ExtentX        =   2990
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   99999999999
               MaxLength       =   17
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
            Begin VB.Label Label63 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปรากฏว่า"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   690
               TabIndex        =   144
               Top             =   225
               Width           =   645
            End
            Begin VB.Label Label47 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "จังหวัด"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8670
               TabIndex        =   143
               Top             =   570
               Width           =   465
            End
            Begin VB.Label Label48 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "อำเภอ/เขต"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4605
               TabIndex        =   142
               Top             =   570
               Width           =   780
            End
            Begin VB.Label Label49 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "แขวง/ตำบล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   510
               TabIndex        =   141
               Top             =   570
               Width           =   825
            End
            Begin VB.Label Label50 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถนน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8790
               TabIndex        =   140
               Top             =   225
               Width           =   345
            End
            Begin VB.Label Label51 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หมู่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7590
               TabIndex        =   139
               Top             =   225
               Width           =   210
            End
            Begin VB.Label Label52 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บ้านเลขที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4725
               TabIndex        =   138
               Top             =   225
               Width           =   660
            End
            Begin VB.Label Label64 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3240
               TabIndex        =   137
               Top             =   930
               Width           =   285
            End
            Begin VB.Label Label65 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เป็นผู้เสนอราคา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   210
               TabIndex        =   136
               Top             =   930
               Width           =   1125
            End
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "พิมพ์บันทึกข้อตกลง"
            Height          =   345
            Left            =   9720
            TabIndex        =   60
            Top             =   4170
            Width           =   1560
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   4
            Left            =   10680
            Picture         =   "frmEMSS854.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   1320
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   3660
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin EMS.SmartTextBox txtComEstimateAmt 
            Height          =   315
            Left            =   9120
            TabIndex        =   49
            Top             =   1680
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtSubGov 
            Height          =   315
            Left            =   1500
            TabIndex        =   38
            Top             =   240
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ฝ่ายบริหารพัสดุ "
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
         Begin EMS.SmartTextBox txtFollowApporve 
            Height          =   315
            Left            =   1500
            TabIndex        =   45
            Top             =   1320
            Width           =   7170
            _ExtentX        =   12647
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ผสก. ต่อท้ายบันทึกฝ่ายบริหารพัสดุ ที่ สก.8/38"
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
         Begin EMS.SmartTextBox txtAppAmountDetail 
            Height          =   315
            Left            =   5370
            TabIndex        =   48
            Top             =   1680
            Width           =   735
            _ExtentX        =   1296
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
         Begin EMS.SmartTextBox txtTel 
            Height          =   315
            Left            =   8535
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   240
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "02-575-0377"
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
         Begin EMS.SmartTextBox txtSubject 
            Height          =   315
            Left            =   1500
            TabIndex        =   43
            Top             =   600
            Width           =   9525
            _ExtentX        =   16801
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "รายงานการแทงจำหน่ายเครื่องจักรกลเสื่อมสภาพ จำนวน 299 รายการ (โดยวิธีการตกลงราคา)"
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
         Begin EMS.SmartTextBox txtInform 
            Height          =   315
            Left            =   1500
            TabIndex        =   44
            Top             =   960
            Width           =   9525
            _ExtentX        =   16801
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ผสก."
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
         Begin EMS.SmartTextBox txtSignPos 
            Height          =   315
            Left            =   6915
            TabIndex        =   59
            Top             =   3870
            Width           =   2220
            _ExtentX        =   3916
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   4
            Left            =   9360
            TabIndex        =   46
            Top             =   1320
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtApprove 
            Height          =   315
            Left            =   1515
            TabIndex        =   85
            Top             =   1680
            Width           =   3180
            _ExtentX        =   5609
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "จำหน่ายเครื่องจักรกลเสื่อมสภาพ"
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
         Begin EMS.ComboSelect cboSignName 
            Height          =   315
            Left            =   6915
            TabIndex        =   58
            Top             =   3480
            Width           =   2220
            _ExtentX        =   3916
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
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   4065
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   240
            Width           =   3960
            _ExtentX        =   6985
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   2940
            TabIndex        =   39
            Top             =   240
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label53 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4770
            TabIndex        =   157
            Top             =   1740
            Width           =   555
         End
         Begin VB.Label Label54 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตามอนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   180
            TabIndex        =   156
            Top             =   1380
            Width           =   1275
         End
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ส่วนราชการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   330
            TabIndex        =   155
            Top             =   285
            Width           =   1095
         End
         Begin VB.Label Label55 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "โทร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8070
            TabIndex        =   154
            Top             =   285
            Width           =   375
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เรื่อง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1050
            TabIndex        =   153
            Top             =   645
            Width           =   375
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เรียน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1050
            TabIndex        =   152
            Top             =   1005
            Width           =   375
         End
         Begin VB.Label Label46 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6495
            TabIndex        =   151
            Top             =   3525
            Width           =   360
         End
         Begin VB.Label Label45 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6225
            TabIndex        =   150
            Top             =   3915
            Width           =   630
         End
         Begin VB.Label Label42 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   8820
            TabIndex        =   149
            Top             =   1380
            Width           =   480
         End
         Begin VB.Label Label43 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "อนุมัติดำเนินการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   148
            Top             =   1740
            Width           =   1305
         End
         Begin VB.Label Label44 
            BackStyle       =   0  'Transparent
            Caption         =   "รายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6120
            TabIndex        =   147
            Top             =   1740
            Width           =   555
         End
         Begin VB.Label Label61 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "คณะกรรมการฯ ประเมินเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6720
            TabIndex        =   146
            Top             =   1740
            Width           =   2325
         End
         Begin VB.Label Label62 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10710
            TabIndex        =   145
            Top             =   1710
            Width           =   345
         End
      End
      Begin VB.Frame fra_User 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   405
         Left            =   60
         TabIndex        =   96
         Top             =   6180
         Width           =   11415
         Begin EMS.SmartTextBox txtCreate_DateTime 
            Height          =   315
            Left            =   3750
            TabIndex        =   97
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546"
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
         Begin EMS.SmartTextBox txtUpdate_DateTime 
            Height          =   315
            Left            =   9465
            TabIndex        =   98
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546"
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
         Begin EMS.SmartTextBox txtCreate_User 
            Height          =   315
            Left            =   870
            TabIndex        =   99
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
         Begin EMS.SmartTextBox txtUpdate_User 
            Height          =   315
            Left            =   6495
            TabIndex        =   100
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8670
            TabIndex        =   104
            Top             =   105
            Width           =   765
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5910
            TabIndex        =   103
            Top             =   90
            Width           =   555
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   102
            Top             =   105
            Width           =   480
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3030
            TabIndex        =   101
            Top             =   105
            Width           =   690
         End
      End
      Begin VB.Frame frabutt 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "&H00E0E0E0&"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   930
         Left            =   60
         TabIndex        =   87
         Top             =   180
         Width           =   11415
         Begin VB.CheckBox chkCancelAll 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยกเลิกประกาศ"
            Height          =   315
            Left            =   1620
            TabIndex        =   7
            Top             =   510
            Width           =   1515
         End
         Begin VB.OptionButton optBidType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประมูล"
            Height          =   255
            Index           =   0
            Left            =   2340
            TabIndex        =   1
            Top             =   180
            Width           =   885
         End
         Begin VB.OptionButton optBidType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตกลงราคา"
            Height          =   255
            Index           =   1
            Left            =   3210
            TabIndex        =   2
            Top             =   180
            Width           =   1065
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1425
            TabIndex        =   0
            Top             =   135
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   6930
            Picture         =   "frmEMSS854.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   135
            Width           =   315
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   11040
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   135
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDoc_No 
            Height          =   315
            Left            =   9075
            TabIndex        =   5
            Top             =   135
            Width           =   1920
            _ExtentX        =   3387
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   0
            Left            =   5805
            TabIndex        =   3
            Top             =   135
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtCANCEL_ANN_REASONALL 
            Height          =   315
            Left            =   4245
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   510
            Width           =   7110
            _ExtentX        =   12541
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label38 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลที่ยกเลิก "
            ForeColor       =   &H00000000&
            Height          =   225
            Left            =   3135
            TabIndex        =   160
            Top             =   540
            Width           =   1110
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   60
            TabIndex        =   105
            Top             =   180
            Width           =   1350
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ประกาศ "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   8085
            TabIndex        =   95
            Top             =   180
            Width           =   975
         End
         Begin VB.Label lblStampDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปิดประกาศ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4650
            TabIndex        =   94
            Top             =   180
            Width           =   1140
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   84
         Top             =   6210
         Width           =   11310
      End
      Begin EMS_Control.SmartTab stbDeal 
         Height          =   375
         Left            =   60
         TabIndex        =   10
         Top             =   1110
         Width           =   7905
         _ExtentX        =   13944
         _ExtentY        =   661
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
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   375
         Left            =   60
         TabIndex        =   9
         Top             =   1110
         Width           =   8085
         _ExtentX        =   14261
         _ExtentY        =   661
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
      Begin VB.Frame frmDoc 
         BackColor       =   &H00F6CB8E&
         Height          =   4665
         Left            =   60
         TabIndex        =   120
         Top             =   1500
         Visible         =   0   'False
         Width           =   11415
         Begin VB.CommandButton cmdPrintPayout 
            Caption         =   "พิมพ์ประกาศขายทอดตลาด"
            Height          =   345
            Left            =   8970
            TabIndex        =   73
            Top             =   4200
            Width           =   2250
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00F6CB8E&
            Height          =   3180
            Left            =   6780
            TabIndex        =   121
            Top             =   270
            Width           =   4530
            Begin EMS.SmartTextBox txtPostionDonName1 
               Height          =   315
               Left            =   960
               TabIndex        =   71
               Top             =   960
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   250
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "นายช่างโยธา"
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
            Begin EMS.SmartTextBox txtAnnRemark 
               Height          =   1260
               Left            =   960
               TabIndex        =   72
               Top             =   1380
               Width           =   3180
               _ExtentX        =   5609
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   250
               MultiLine       =   -1  'True
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "หมายเหตุของการขายทอดตลาดในครั้งนี้"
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
            Begin EMS.ComboSelect cboDocName1 
               Height          =   315
               Left            =   960
               TabIndex        =   70
               Top             =   540
               Width           =   2760
               _ExtentX        =   4868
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
            Begin VB.Label Label36 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   225
               TabIndex        =   124
               Top             =   1395
               Width           =   675
            End
            Begin VB.Label Label37 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   300
               TabIndex        =   123
               Top             =   975
               Width           =   600
            End
            Begin VB.Label Label35 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   705
               TabIndex        =   122
               Top             =   615
               Width           =   195
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   4230
            Picture         =   "frmEMSS854.frx":0E00
            Style           =   1  'Graphical
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   2385
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskAuctionTime 
            Height          =   330
            Left            =   2940
            TabIndex        =   69
            Top             =   3165
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAnnSubject 
            Height          =   315
            Left            =   1845
            TabIndex        =   61
            Top             =   420
            Width           =   4845
            _ExtentX        =   8546
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ขายทอดตลาดเครื่องจักรกล"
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
         Begin EMS.SmartTextBox txtAnnWish 
            Height          =   315
            Left            =   2940
            TabIndex        =   62
            Top             =   825
            Width           =   3720
            _ExtentX        =   6562
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "เครื่องจักรกล"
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
         Begin EMS.SmartTextBox txtAnnErnAmt 
            Height          =   315
            Left            =   2940
            TabIndex        =   63
            Top             =   1200
            Width           =   1770
            _ExtentX        =   3122
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtAnnShowPlace 
            Height          =   315
            Left            =   2940
            TabIndex        =   64
            Top             =   1605
            Width           =   3720
            _ExtentX        =   6562
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "สำนักเครื่องกลและสื่อสาร"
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
         Begin EMS.SmartTextBox txtAnnShowPlaceby 
            Height          =   315
            Left            =   2940
            TabIndex        =   65
            Top             =   1995
            Width           =   3720
            _ExtentX        =   6562
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "(โดยเจ้าหน้าที่พัสดุเป็นผู้นำไปดูและชี้แจง)(คลังพัสดุ)"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   2940
            TabIndex        =   66
            Top             =   2385
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAnnAuctionPlace 
            Height          =   315
            Left            =   2940
            TabIndex        =   68
            Top             =   2775
            Width           =   3720
            _ExtentX        =   6562
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "บริษัท สหการประมูล จำกัด"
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
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "น. เป็นต้นไป"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3495
            TabIndex        =   133
            Top             =   3210
            Width           =   990
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตั้งแต่เวลา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2085
            TabIndex        =   132
            Top             =   3210
            Width           =   765
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ณ ที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2490
            TabIndex        =   131
            Top             =   2820
            Width           =   360
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประมูลในวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1860
            TabIndex        =   130
            Top             =   2430
            Width           =   1035
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ในวันและเวลาราชการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1275
            TabIndex        =   129
            Top             =   2040
            Width           =   1620
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ให้ติดต่อขอดูสภาพสิ่งของที่จะขายได้ ณ ที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   128
            Top             =   1650
            Width           =   2790
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เงินสดหรือแคชชียร์เช็คเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   600
            TabIndex        =   127
            Top             =   1260
            Width           =   2295
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "มีความประสงค์จะขายทอดตลาด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   126
            Top             =   870
            Width           =   2205
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เรื่อง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1350
            TabIndex        =   125
            Top             =   465
            Width           =   405
         End
      End
      Begin VB.Frame frmComitte 
         BackColor       =   &H00F6CB8E&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4665
         Left            =   60
         TabIndex        =   108
         Top             =   1470
         Width           =   11415
         Begin VB.Frame Frame5 
            BackColor       =   &H00F6CB8E&
            Caption         =   "กรรมการประเมินราคาขั้นต่ำ"
            Height          =   1755
            Left            =   240
            TabIndex        =   112
            Top             =   360
            Width           =   11040
            Begin EMS.ComboSelect cboCommittee_min1 
               Height          =   315
               Left            =   2985
               TabIndex        =   26
               Top             =   330
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPosition_1 
               Height          =   315
               Left            =   8310
               TabIndex        =   27
               Top             =   330
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.ComboSelect cboCommittee_min2 
               Height          =   315
               Left            =   2985
               TabIndex        =   28
               Top             =   780
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPosition_2 
               Height          =   315
               Left            =   8310
               TabIndex        =   29
               Top             =   780
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.ComboSelect cboCommittee_min3 
               Height          =   315
               Left            =   2985
               TabIndex        =   30
               Top             =   1230
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPosition_3 
               Height          =   315
               Left            =   8310
               TabIndex        =   31
               Top             =   1230
               Width           =   2535
               _ExtentX        =   4471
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
            Begin VB.Label Label60 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประธานคณะกรรมการประเมินราคาขั้นต่ำ "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   75
               TabIndex        =   119
               Top             =   375
               Width           =   2880
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรรมการประเมินราคาขั้นต่ำ "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   945
               TabIndex        =   118
               Top             =   825
               Width           =   2010
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรรมการประเมินราคาขั้นต่ำ "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   945
               TabIndex        =   117
               Top             =   1275
               Width           =   2010
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งประธานคณะกรรมการ"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6075
               TabIndex        =   116
               Top             =   300
               Width           =   2130
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเมินราคาขั้นต่ำ "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6090
               TabIndex        =   115
               Top             =   480
               Width           =   1350
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   5640
               TabIndex        =   114
               Top             =   810
               Width           =   2565
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   5640
               TabIndex        =   113
               Top             =   1260
               Width           =   2565
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00F6CB8E&
            Caption         =   "กรรมการขายทอดตลาด"
            Height          =   1890
            Left            =   240
            TabIndex        =   109
            Top             =   2310
            Width           =   11040
            Begin EMS.ComboSelect cboCommittee_Sale1 
               Height          =   315
               Left            =   2985
               TabIndex        =   32
               Top             =   315
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.ComboSelect cboCommittee_Sale3 
               Height          =   315
               Left            =   2970
               TabIndex        =   36
               Top             =   1170
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPositionSale1 
               Height          =   315
               Left            =   8310
               TabIndex        =   33
               Top             =   330
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPositionSale3 
               Height          =   315
               Left            =   8310
               TabIndex        =   37
               Top             =   1170
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.ComboSelect cboCommittee_Sale2 
               Height          =   315
               Left            =   2985
               TabIndex        =   34
               Top             =   735
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPositionSale2 
               Height          =   315
               Left            =   8310
               TabIndex        =   35
               Top             =   735
               Width           =   2535
               _ExtentX        =   4471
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
            Begin VB.Label lblPresidentComittee 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งประธานคณะกรรมการ"
               ForeColor       =   &H00C00000&
               Height          =   195
               Index           =   0
               Left            =   6120
               TabIndex        =   165
               Top             =   285
               Width           =   2130
            End
            Begin VB.Label lblPresidentComittee 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ขายทอดตลาด"
               ForeColor       =   &H00C00000&
               Height          =   195
               Index           =   1
               Left            =   6120
               TabIndex        =   164
               Top             =   465
               Width           =   945
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   1320
               TabIndex        =   163
               Top             =   795
               Width           =   1650
            End
            Begin VB.Label lblComiitteSales1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งกรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6000
               TabIndex        =   162
               Top             =   795
               Width           =   2250
            End
            Begin VB.Label lblComiitteSales2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งกรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6000
               TabIndex        =   161
               Top             =   1230
               Width           =   2250
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   1320
               TabIndex        =   111
               Top             =   1230
               Width           =   1650
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประธานคณะกรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   450
               TabIndex        =   110
               Top             =   375
               Width           =   2520
            End
         End
      End
      Begin VB.Frame frmGrid 
         BackColor       =   &H00F6CB8E&
         Height          =   4665
         Left            =   60
         TabIndex        =   88
         Top             =   1500
         Width           =   11415
         Begin VB.CheckBox chkCancelDetail 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ยกเลิก"
            Height          =   195
            Left            =   330
            TabIndex        =   158
            Top             =   4335
            Width           =   780
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   10230
            TabIndex        =   23
            Top             =   3210
            Width           =   1095
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   10230
            TabIndex        =   25
            Top             =   3960
            Width           =   1095
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10230
            TabIndex        =   24
            Top             =   3585
            Width           =   1095
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   2685
            Left            =   90
            TabIndex        =   11
            Top             =   120
            Width           =   11235
            _ExtentX        =   19817
            _ExtentY        =   4736
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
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
            FormatStyle(1)  =   "frmEMSS854.frx":1500
            FormatStyle(2)  =   "frmEMSS854.frx":165C
            FormatStyle(3)  =   "frmEMSS854.frx":170C
            FormatStyle(4)  =   "frmEMSS854.frx":17C0
            FormatStyle(5)  =   "frmEMSS854.frx":1898
            FormatStyle(6)  =   "frmEMSS854.frx":1950
            ImageCount      =   0
            PrinterProperties=   "frmEMSS854.frx":1A30
         End
         Begin EMS.SmartTextBox txtPart_Code 
            Height          =   315
            Left            =   660
            TabIndex        =   15
            Top             =   3570
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtCurrent_Price 
            Height          =   315
            Left            =   2340
            TabIndex        =   19
            Top             =   3930
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtLast_Sale_Price 
            Height          =   315
            Left            =   8820
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   3570
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtPrice_Min 
            Height          =   315
            Left            =   5250
            TabIndex        =   20
            Top             =   3930
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtPart_Name 
            Height          =   315
            Left            =   2340
            TabIndex        =   16
            Top             =   3570
            Width           =   4245
            _ExtentX        =   7488
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtPrice_Sale 
            Height          =   315
            Left            =   8820
            TabIndex        =   21
            Top             =   3930
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   8820
            TabIndex        =   18
            Top             =   3210
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtMake_Name 
            Height          =   315
            Left            =   2340
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   3210
            Width           =   4245
            _ExtentX        =   7488
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtMake_Code 
            Height          =   315
            Left            =   660
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   3210
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtCANCEL_ANN_REASON 
            Height          =   315
            Left            =   2340
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   4290
            Width           =   7830
            _ExtentX        =   13811
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtTotPriceSale 
            Height          =   315
            Left            =   8820
            TabIndex        =   12
            Top             =   2850
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาขายทอดตลาด (รวม)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7035
            TabIndex        =   166
            Top             =   2880
            Width           =   1710
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลที่ยกเลิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1245
            TabIndex        =   159
            Top             =   4335
            Width           =   1065
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   107
            Top             =   3255
            Width           =   300
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8265
            TabIndex        =   106
            Top             =   3240
            Width           =   540
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาขายทอดตลาดครั้งสุดท้าย "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6720
            TabIndex        =   93
            Top             =   3615
            Width           =   2085
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาที่เหลือในปัจจุบัน(จน.6)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   92
            Top             =   3975
            Width           =   1965
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาประเมินขั้นต่ำ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   3885
            TabIndex        =   91
            Top             =   3975
            Width           =   1350
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาขายทอดตลาด "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7470
            TabIndex        =   90
            Top             =   3975
            Width           =   1335
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "พัสดุ  "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   285
            TabIndex        =   89
            Top             =   3615
            Width           =   405
         End
      End
      Begin VB.Label lblDocStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8160
         TabIndex        =   167
         Top             =   1140
         Width           =   555
      End
   End
End
Attribute VB_Name = "frmEMSS854"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS854"
Private Const SCREEN_ID = "EMSS854"
Private Const TITLE_NAME = "ประกาศขายทอดตลาด"
Private Const MAIN_WIDTH = 11550
Private Const MAIN_HEIGHT = 6630
Private Const MAIN_TOP = -45
Private Const MAIN_LEFT = 90
'############# command #####################
Private Const FBUTTOM_WIDTH = 11445
Private Const FBUTTOM_HEIGHT = 510
Private Const FBUTTOM_TOP = 6660
Private Const FBUTTOM_LEFT = 90
'############### Shape Back Ground #########
Private Const SHAPE_WIDTH = 11415
Private Const SHAPE_HEIGHT = 3420
Private Const SHAPE_TOP = 2760
Private Const SHAPE_LEFT = 60
'############## TAB CONTROL ################
Private Const TAB_WIDTH = 2580
Private Const TAB_HEIGHT = 375
Private Const TAB_TOP = 2325
Private Const TAB_LEFT = 135
'############# fra_1 frmGrid #####################
Private Const FRA_CONTROL_WIDTH = 11295
Private Const FRA_CONTROL_HEIGHT = 3345
Private Const FRA_CONTROL_TOP = 2790
Private Const FRA_CONTROL_LEFT = 120
Private Const CONST_Y = "Y"
Private Const CONST_N = "N"
Private Const CONST_O = "O"
Private Const CONST_W = "W"
Private Const CONST_C = "C"
Private Const CONST_Y_DETAIL = "ยกเลิกขายทอดตลาด"
Private Const CONST_N_DETAIL = "ขายทอดตลาด"
Private Const CONST_COL_COUNT = 19
Private Const CONST_NO = 0
Private Const CONST_DOC_NO = 1   ' เลขที่ จ.น. 5
Private Const CONST_MAKE_CODE = 2 '   ยี่ห้อ
Private Const CONST_MAKE_NAME = 3 '   ชื่อยี่ห้อ
Private Const CONST_PART_CODE = 4 '   หมายเลขพัสดุ
Private Const CONST_PART_NAME = 5 '   ชื่อพัสดุ
Private Const CONST_QUANTITY = 6  ' จำนวน
Private Const CONST_PRICE_MIN = 7 '   ประเมินราคาขั้นต่ำ
Private Const CONST_CURRENT_PRICE = 8 '  ราคาปัจจุบัน
Private Const CONST_LAST_SALES_PRICE = 9 '  ราคาขายทอดตลาดครั้งหลังสุด
Private Const CONST_PRICE_SALES = 10 ' ราคาขาย
Private Const CONST_PART_DISPOSAL_D_ID = 11 '   Id ของ DISPOSAL_D
Private Const CONST_PART_DISPOSAL_ID = 12 '  Id ของ DISPOSAL
Private Const CONST_JN5_D_ID = 13 '  ID JN5_D_ID
Private Const CONST_MAKE_ID = 14 '  ID ยี่ห้อ
Private Const CONST_STATUS = 15
Private Const CONST_CANCEL_ANN_REASON = 16 '   สาเหตุที่ยกเลิกประกาศขายทอดตลาด
Private Const CONST_CANCEL_ANN_FLAG = 17 ' สถานะยกเลิกประกาศขายทอดตลาดรายคัน Y:  ยกเลิกประกาศ N:  ใช้งาน
Private Const CONST_JN5DOC_DATE = 18
'############# สำหรับ popup จน 5 #####################################
Private Const ACT_CONST_COL_COUNT = 13
Private Const ACT_CONST_SELECT = 0
Private Const ACT_CONST_BUDGET_YEAR = 1
Private Const ACT_CONST_DOC_NO = 2
Private Const ACT_CONST_DOC_DATE = 3
Private Const ACT_CONST_MAKE_CODE = 4
Private Const ACT_CONST_MAKE_NAME = 5
Private Const ACT_CONST_PART_CODE = 6
Private Const ACT_CONST_PART_NAME = 7
Private Const ACT_CONST_QUANTITY = 8
Private Const ACT_CONST_CURRENT_PRICE = 9
Private Const ACT_CONST_LAST_SALES_PRICE = 10
Private Const ACT_CONST_JN5_D_ID = 11
Private Const ACT_CONST_FLAG_HAVE_DIS = 12
'##############################################################
Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private mConPrv() As String
Private mConPrvID As String
Private mConPrvName As String
Private sJN5Date As String
Private mScreenMasterMode As TypeMode
Private mScreenDetailMode As TypeMode
Private mCGridEx  As CGridEX
Private mCArray  As CgrdArray
Private mEDocNo As String
Private mOBJECT_CODE As String
Private out_ANN_SUBJECT As String
Private out_ANN_WISH As String
Private out_ANN_ERN_AMT As String
Private out_ANN_SHOW_PLACE As String
Private out_ANN_SHOW_PLACE_BY As String
Private out_ANN_AUCTION_PLACE As String
Private out_ANN_AUCTION_DATETIME As String
Private out_ANN_SIGN_NAME As String
Private out_ANN_SIGN_POS As String
Private out_ANN_REMARK As String
Private out_NOTE_ORG_PART As String
Private out_NOTE_SUBJECT As String
Private out_NOTE_INFORM As String
Private out_NOTE_APPR_DESC As String
Private out_NOTE_APPR_DATE As String
Private out_NOTE_APPR_PROC_DESC As String
Private out_NOTE_APPR_PROC_AMT As String
Private out_NOTE_COST_AMT As String
Private out_NOTE_BIDDER_NAME As String
Private out_NOTE_BIDDER_NO As String
Private out_NOTE_BIDDER_MOO As String
Private out_NOTE_BIDDER_ROAD As String
Private out_NOTE_BIDDER_TUMBON As String
Private out_NOTE_BIDDER_AMPHUR As String
Private out_NOTE_BIDDER_PROVINCE As String
Private out_NOTE_BIDDER_PRICE As String
Private out_NOTE_SIGN_NAME As String
Private out_NOTE_SIGN_POS As String
Private mCanEDIT As String
Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Add
   mScreenDetailMode.Mode = Initial
   Call mCArray.Clear
   Call mCGridEx.Rebind
   Call bSetUI(mScreenMasterMode.Mode)
   mLock.UnlockUI
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
   optBidType.Item(0).value = True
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

Private Sub Case_AddData()
   On Error GoTo ErrHandle
   cmdAddDetail.enabled = False
   cmdEditDetail.enabled = True
   cmdDeleteDetail.enabled = True
   cmdFind(1).enabled = True
   cmdEditDetail.Caption = "ตกลง"
   cmdDeleteDetail.Caption = "ยกเลิก"
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddData")
   Err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  Call ShowPopUpJN5
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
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
   Dim blnEdit As Boolean
   Dim ErrCode As Long
   If mScreenMasterMode.Mode = Edit Then blnEdit = True Else blnEdit = False
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   If blnEdit Then
      txtDOC_NO.Text = mEDocNo
      If Not LoadData(ErrCode, "E", mEDocNo) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(ErrCode)
      If ErrCode <> RET_DATA_NOT_FOUND Then
         Call Check_DocStatus(Trim$(txtYear.tag))
      End If
      Call FillData
   Else
      txtDOC_NO.Text = ""
   End If
   mLock.UnlockUI
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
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

Private Sub Chk_Enable_Master(ByVal ErrCode As Long)
   On Error GoTo ErrHandle
   If ErrCode = RET_DATA_NOT_FOUND Then
      cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
      cmdSaveDetail.enabled = False
      cmdPrintPayout.enabled = False
      cmdEdit.Visible = False: cmdEdit.enabled = False
      cmdDelete.Visible = False: cmdDelete.enabled = False
      cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
      cmdSave.Visible = False: cmdSave.enabled = False
      cmdCancel.Visible = False: cmdCancel.enabled = False
      cmdExit.Visible = True: cmdExit.enabled = True
      cmdPrint.Visible = False: cmdPrint.enabled = False
      cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
   Else
      cmdPrintPayout.enabled = cBoolTag(cmdPrintPayout.tag)
      cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
      cmdSaveDetail.enabled = cBoolTag(cmdSaveDetail.tag)
      cmdEdit.Visible = True: cmdEdit.enabled = cBoolTag(cmdEdit.tag)   'True
      cmdDelete.Visible = True: cmdDelete.enabled = cBoolTag(cmdDelete.tag)   'True
      cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)   'True
      cmdSave.Visible = False: cmdSave.enabled = False
      cmdCancel.Visible = False: cmdCancel.enabled = False
      cmdExit.Visible = True: cmdExit.enabled = True
      cmdPrint.Visible = True: cmdPrint.enabled = cBoolTag(cmdPrint.tag)    'True
      cmdPrintMin.Visible = True: cmdPrintMin.enabled = cBoolTag(cmdPrintMin.tag)    'True
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClickCalendar(MskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   MskDate(Index).SetFocus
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

Private Sub Chk_Enable_Cmd_Detail()
   On Error GoTo ErrHandle
   cmdAddDetail.enabled = True
   If grdEX.ItemCount > 0 Then
      cmdEditDetail.enabled = True
      cmdDeleteDetail.enabled = True
   Else
      cmdEditDetail.enabled = False
      cmdDeleteDetail.enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd_Detail")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   mScreenMasterMode.Mode = Initial
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   txtDOC_NO.Text = ""
   mLock.UnlockUI
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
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

Private Sub cmdDeleteDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim iRow As Long
'************** Mode add **********
   If mScreenDetailMode.Mode = Add Then
      cmdEditDetail.Caption = "แก้ไขรายการ"
      cmdDeleteDetail.Caption = "ลบรายการ"
      Call ClearData_Detail
      Call FillData
      mScreenDetailMode.Mode = Initial
      mLock.UnlockUI
      If grdEX.enabled Then grdEX.SetFocus
      GoTo BEFORE_EXIT
   End If
'************** Mode Delete **********
   If grdEX.Row > 0 Then
      If mCArray.ItemCount > 0 Then
         iRow = grdEX.Row
         If MsgBox(GetMsg(Delete_Data_Confirm, "พัสดุ " & txtPart_Code.Text & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
            mCArray.Remove grdEX.RowIndex(grdEX.Row)
            Call ListOrderSeq
            mCGridEx.Rebind
            If grdEX.ItemCount <> 0 Then
              grdEX.Row = iRow
            End If
            Call Chk_Enable_Cmd_Detail
            Call FillData
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListOrderSeq()
   On Error GoTo ErrHandle
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, CONST_NO) = i
   Next
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle
   Dim flag_opt As Boolean
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mCanEDIT = "N" Then
      Call GetResMsg(0, "เลขที่ประกาศนี้ มีผลการขายทอดตลาดแล้ว ไม่สามารถแก้ไขได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   flag_opt = optBidType(0).value
   mScreenMasterMode.Mode = Edit
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   If flag_opt Then
      optBidType(0).value = True
   Else
      optBidType(1).value = True
   End If
   Call Chk_Enable_Cmd_Detail
   Call FillData
   mEDocNo = Trim$(txtDOC_NO.Text)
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

Private Sub FillData()
   On Error GoTo ErrHandle
   Dim sMachine As String, sMachineID As String
   If mCArray.ItemCount > 0 Then
   
        txtMake_Code.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_CODE))
        txtMake_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_NAME))
        txtPart_Code.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_CODE))
        txtPart_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_NAME))
        txtLast_Sale_Price.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_LAST_SALES_PRICE), 2, True)
        txtQuantity.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_QUANTITY), 0, True)
        txtCurrent_Price.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CURRENT_PRICE), 2, True)
        Call FillTotalPriceSale
        txtPrice_Sale.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_SALES), 2, True)
        txtPrice_Min.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_MIN), 2, True)
        txtCANCEL_ANN_REASON.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CANCEL_ANN_REASON))
           If (Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CANCEL_ANN_FLAG)) = CONST_Y) Then
               chkCancelDetail.value = 1
           Else
               chkCancelDetail.value = 0
           End If
        If mScreenMasterMode.Mode <> Initial Then
            Call Lock_ForEdit(True, True, False)
        Else
            Call Lock_ForEdit(False, False)
        End If
   Else
        Call ClearData_Detail
        If mScreenMasterMode.Mode <> Initial Then
            Call Lock_ForEdit(False, True)
        Else
            Call Lock_ForEdit(False, False)
        End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData_Detail()
   On Error GoTo ErrHandle
   txtMake_Code.Text = ""
   txtMake_Name.Text = ""
   txtPart_Code.Text = ""
   txtPart_Code.tag = ""
   txtPart_Name.Text = ""
   txtLast_Sale_Price.Text = ""
   txtQuantity.Text = ""
   txtCurrent_Price.Text = ""
   Call FillTotalPriceSale(True)
   txtPrice_Sale.Text = ""
   txtPrice_Min.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Lock_ForEdit(blnLock As Boolean, ByVal EnabledCmdAdd As Boolean, Optional ByVal blnFind As Boolean = True)
   On Error GoTo ErrHandle
   cmdAddDetail.enabled = EnabledCmdAdd
   If Not blnLock Then
      cmdDeleteDetail.enabled = False
      cmdEditDetail.enabled = False
      txtPrice_Min.Locked = True: txtPrice_Min.TabStop = False
   Else
      cmdDeleteDetail.enabled = True
      cmdEditDetail.enabled = True
      txtPrice_Min.Locked = False: txtPrice_Min.TabStop = True
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   Err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
   On Error GoTo ErrHandle
   Validate_Detail = False
   Dim dblPrice As Double
   If Trim$(txtPart_Code.Text) = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPart_Code.enabled Then txtPart_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If blncmdAdd Then
      If mCArray.FindItem(CONST_PART_CODE, Trim$(txtPart_Code.Text)) <> 0 Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cmdFind(1).enabled Then cmdFind(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtPrice_Min.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ราคาประเมินขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrice_Min.enabled Then txtPrice_Min.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtPrice_Min.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาประเมินขั้นต่ำ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPrice_Min.Visible And txtPrice_Min.enabled Then txtPrice_Min.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   Validate_Detail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'************** Mode add **********
   If mScreenDetailMode.Mode = Add Then
      If Not Validate_Detail(True) Then GoTo BEFORE_EXIT
      Call Add_Data_To_Grid(True)
      Call ClearData_Detail
      mLock.UnlockUI
      If cmdFind(1).enabled Then cmdFind(1).SetFocus
      GoTo BEFORE_EXIT
   Else
      '************** Mode Edit **********
      If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
      Call Add_Data_To_Grid(False)
      Call FillData
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim pData(CONST_COL_COUNT - 1) As String
   pData(CONST_PRICE_MIN) = Trim$(txtPrice_Min.Text)
   pData(CONST_PRICE_SALES) = Trim$(txtPrice_Sale.Text)
   If chkCancelDetail.value = 1 Then
       pData(CONST_CANCEL_ANN_FLAG) = CONST_Y
       pData(CONST_STATUS) = CONST_Y_DETAIL
    Else
        pData(CONST_CANCEL_ANN_FLAG) = CONST_N
        pData(CONST_STATUS) = CONST_N_DETAIL
    End If
    pData(CONST_CANCEL_ANN_REASON) = Trim$(txtCANCEL_ANN_REASON.Text)
   If blnAdd Then
   '   pData(CONST_NO) = grdEX.ItemCount + 1
   '   pData(CONST_PART_DISPOSAL_D_ID) = ""
   '   pData(CONST_PART_DISPOSAL_ID) = ""
   '   mCArray.Add pData
   '   mCGridEx.Rebind
   '   grdEX.Row = grdEX.ItemCount
   Else
      iRow = grdEX.Row
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_MIN) = Format_Number(pData(CONST_PRICE_MIN), 2, True)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_SALES) = Format_Number(pData(CONST_PRICE_SALES), 2, True)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CANCEL_ANN_REASON) = pData(CONST_CANCEL_ANN_REASON)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_STATUS) = pData(CONST_STATUS)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CANCEL_ANN_FLAG) = pData(CONST_CANCEL_ANN_FLAG)
      mCGridEx.Rebind
      grdEX.Row = iRow
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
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

Private Sub cmdFind_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 0 Then
      Call ShowPopUpDocNo  'หา ครั้งที่ประกาศ
      mLock.UnlockUI
      If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpJN5()
   On Error GoTo ErrHandle
   Dim mArrayAction As CgrdArray
   Dim frm As frmEMSS832
   Set mArrayAction = New CgrdArray
   Call mArrayAction.init(ACT_CONST_COL_COUNT)
   Set frm = New frmEMSS832
   frm.gCase = gConstCasePART
   frm.gORG_ID = gUser.ORG_ID
   frm.gService_Option = gConstCaseJN5_FROM_DIS
   Set frm.gArrayAction = mCArray
   Set frm.gArrayResult = mArrayAction
   Load frm
   frm.show vbModal
   If frm.gConfirm Then
      If Not MakeAction(mArrayAction) Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      mCGridEx.Rebind
      grdEX.Row = mCArray.ItemCount
      Call FillData
      mLock.UnlockUI
      If grdEX.enabled Then grdEX.SetFocus
   Else
      Unload frm
   End If
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpJN5")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpJN5", gErrhandler.LastErrMsg
End Sub

Private Function MakeAction(pArrayAction As CgrdArray) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim pData(CONST_COL_COUNT - 1) As String
   Dim iSeqNo As Long, lngCountRow As Long
   MakeAction = False
   lngCountRow = 0
   iSeqNo = mCArray.ItemCount
   For i = 1 To pArrayAction.ItemCount
      If val(pArrayAction.data(i, ACT_CONST_SELECT)) <> 0 Then
         If Trim$(pArrayAction.data(i, ACT_CONST_FLAG_HAVE_DIS)) = "Y" Then
            Call GetResMsg(0, "เลขที่ จน.5 " & Trim$(pArrayAction.data(i, ACT_CONST_DOC_NO)) & " ถูกนำมาประกาศขายทอดตลาดแล้ว ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mCArray.Clear
            grdEX.Rebind
            GoTo BEFORE_EXIT
         End If
         lngCountRow = lngCountRow + 1
         pData(CONST_NO) = iSeqNo + lngCountRow
         pData(CONST_PART_DISPOSAL_D_ID) = ""
         pData(CONST_PART_DISPOSAL_ID) = ""
         pData(CONST_JN5_D_ID) = Trim$(pArrayAction.data(i, ACT_CONST_JN5_D_ID))
         pData(CONST_DOC_NO) = Trim$(pArrayAction.data(i, ACT_CONST_DOC_NO))
         pData(CONST_JN5DOC_DATE) = Trim$(pArrayAction.data(i, ACT_CONST_DOC_DATE))
         pData(CONST_MAKE_ID) = ""
         pData(CONST_MAKE_CODE) = Trim$(pArrayAction.data(i, ACT_CONST_MAKE_CODE))
         pData(CONST_MAKE_NAME) = Trim$(pArrayAction.data(i, ACT_CONST_MAKE_NAME))
         pData(CONST_PART_CODE) = Trim$(pArrayAction.data(i, ACT_CONST_PART_CODE))
         pData(CONST_PART_NAME) = Trim$(pArrayAction.data(i, ACT_CONST_PART_NAME))
         pData(CONST_QUANTITY) = Format_Number(Trim$(pArrayAction.data(i, ACT_CONST_QUANTITY)), 0, True)
         pData(CONST_CURRENT_PRICE) = Format_Number(Trim$(pArrayAction.data(i, ACT_CONST_CURRENT_PRICE)), 2, True)
         pData(CONST_LAST_SALES_PRICE) = Format_Number(Trim$(pArrayAction.data(i, ACT_CONST_LAST_SALES_PRICE)), 2, True)
         pData(CONST_PRICE_MIN) = "0.00"
         pData(CONST_PRICE_SALES) = "0.00"
         If pData(CONST_JN5DOC_DATE) <> "" Then
            sJN5Date = pData(CONST_JN5DOC_DATE)
         End If
         mCArray.Add pData
      End If
   Next
   MakeAction = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeAction")
   Err.Raise gErrhandler.LastErrNo, "MakeAction", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpDocNo()
   On Error GoTo ErrHandle
   Dim s_BUDGET_YEAR As String, s_DOC_NO As String
   Dim s_DOC_DATE As String, s_DISPOSAL_ID As String
   Dim s_CREATE_USER As String, s_CREATE_DATETIME As String
   Dim s_UPDATE_USER As String, s_UPDATE_DATETIME As String
   Dim ErrCode As Long
   Dim FrmPopUp As frmEMSS841
   Set FrmPopUp = New frmEMSS841
   FrmPopUp.gCase = gConstCasePART
   FrmPopUp.gDISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   Load FrmPopUp
   FrmPopUp.show vbModal
   If FrmPopUp.gConfirm Then
      s_BUDGET_YEAR = FrmPopUp.gBUDGET_YEAR
      s_DOC_NO = FrmPopUp.gDOC_NO
      s_DOC_DATE = FrmPopUp.gDOC_DATE
      s_DISPOSAL_ID = FrmPopUp.gDISPOSAL_ID
      s_CREATE_USER = FrmPopUp.gCREATE_USER
      s_CREATE_DATETIME = FrmPopUp.gCREATE_DATETIME
      s_UPDATE_USER = FrmPopUp.gUPDATE_USER
      s_UPDATE_DATETIME = FrmPopUp.gUPDATE_DATETIME
      Unload FrmPopUp
      Me.MousePointer = 11
      Screen.MousePointer = 11
      Call bSetUI(mScreenMasterMode.Mode)
      txtDOC_NO.Text = s_DOC_NO
      If Not LoadData(ErrCode, "S", s_DISPOSAL_ID) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(ErrCode)
      If ErrCode <> RET_DATA_NOT_FOUND Then
         Call Check_DocStatus(Trim$(txtYear.tag))
      End If
      Call FillData
      If ErrCode <> RET_DATA_NOT_FOUND Then
         txtYear.Text = s_BUDGET_YEAR
         If s_DOC_DATE <> "" Then
            MskDate(0).Text = s_DOC_DATE
         End If
         txtDOC_NO.tag = s_DISPOSAL_ID
         txtCreate_User.Text = s_CREATE_USER
         txtCreate_DateTime.Text = s_CREATE_DATETIME
         txtUpdate_User.Text = s_UPDATE_USER
         txtUpdate_DateTime.Text = s_UPDATE_DATETIME
      End If
   Else
      Unload FrmPopUp
   End If
BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub


'Private Function Validate_Master() As Boolean
'   On Error GoTo ErrHandle
'   Validate_Master = False
'   If Trim$(txtDOC_NO.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ประกาศ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not Validate_Year(txtYear, True) Then
'      mLock.UnlockUI
'      txtYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If MskDate(0).Text = gConstMskDate Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ปิดประกาศ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If MskDate(0).enabled Then MskDate(0).SetFocus
'      GoTo BEFORE_EXIT
'   Else
'      If Not Validate_Date_MaskEd(MskDate(0), "วันที่ปิดประกาศ", True) Then
'         mLock.UnlockUI
'         If MskDate(0).enabled Then MskDate(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
'   If Trim$(cboCommittee_min1.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If cboCommittee_min1.Visible And cboCommittee_min1.enabled Then cboCommittee_min1.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(txtPosition_1.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If txtPosition_1.Visible And txtPosition_1.enabled Then txtPosition_1.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(cboCommittee_min2.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If cboCommittee_min2.Visible And cboCommittee_min2.enabled Then cboCommittee_min2.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(txtPosition_2.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If txtPosition_2.Visible And txtPosition_2.enabled Then txtPosition_2.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(cboCommittee_min3.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If cboCommittee_min3.Visible And cboCommittee_min3.enabled Then cboCommittee_min3.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_min3.Text) Then
'      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการประเมินราคาขั้นต่ำซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If cboCommittee_min2.Visible And cboCommittee_min2.enabled Then cboCommittee_min2.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(txtPosition_3.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If txtPosition_3.Visible And txtPosition_3.enabled Then txtPosition_3.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(cboCommittee_Sale1.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If cboCommittee_Sale1.Visible And cboCommittee_Sale1.enabled Then cboCommittee_Sale1.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(cboCommittee_Sale2.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If cboCommittee_Sale2.Visible And cboCommittee_Sale2.enabled Then cboCommittee_Sale2.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(cboCommittee_Sale3.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Trim$(cboCommittee_Sale2.Text) = Trim$(cboCommittee_Sale3.Text) Then
'      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการขายทอดตลาดซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(1) = True
'      stbDeal.Selected(1) = True
'      If cboCommittee_Sale2.Visible And cboCommittee_Sale2.enabled Then cboCommittee_Sale2.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If MskDate(1).Text <> gConstMskDate Then
'      If Not Validate_Date_MaskEd(MskDate(1), "วันที่ประมูล", False) Then
'         mLock.UnlockUI
'         stbDetail.Selected(2) = True
'         If MskDate(1).enabled Then MskDate(1).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
'   If Not CheckDataInGrid Then GoTo BEFORE_EXIT
'   Validate_Master = True
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
'   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
'End Function
Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   Dim sTempDisDate As String
   Dim sTempBefDate As String
   Dim strCommDup As String
   Set cls = New clsValidateCboOfficer
   Validate_Master = False
   If Trim$(txtDOC_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ประกาศ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If MskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date(MskDate(0).Text, False, , "วันที่ปิดประกาศ", , False) Then
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
         If Not Validate_Date_InBudgetYear(MskDate(0).Text, txtYear.Text) Then
            mLock.UnlockUI
            If MskDate(0).enabled Then MskDate(0).SetFocus
            GoTo BEFORE_EXIT
         End If
   End If
   
   If MskDate(0).Text <> gConstMskDate Then
      sTempDisDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
      sTempBefDate = Replace(DateDMY2YMD(sJN5Date), "-", "")
      If val(sTempBefDate) > val(sTempDisDate) Then
         Call GetResMsg(0, "วันที่ปิดประกาศ ต้องไม่น้อยกว่า วันที่จัดทำ จน.5 (" & sJN5Date & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckDataInGrid Then GoTo BEFORE_EXIT
      
   If Trim$(cboCommittee_min1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min1.Visible And cboCommittee_min1.enabled Then cboCommittee_min1.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPosition_1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If txtPosition_1.Visible And txtPosition_1.enabled Then txtPosition_1.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommittee_min2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min2.Visible And cboCommittee_min2.enabled Then cboCommittee_min2.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPosition_2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If txtPosition_2.Visible And txtPosition_2.enabled Then txtPosition_2.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommittee_min3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min3.Visible And cboCommittee_min3.enabled Then cboCommittee_min3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_min2.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการ และ กรรมการประเมินราคาขั้นต่ำซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min2.Visible And cboCommittee_min2.enabled Then cboCommittee_min2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_min3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการ และ กรรมการประเมินราคาขั้นต่ำซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min3.Visible And cboCommittee_min3.enabled Then cboCommittee_min3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_min3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการประเมินราคาขั้นต่ำซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min3.Visible And cboCommittee_min3.enabled Then cboCommittee_min3.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPosition_3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If txtPosition_3.Visible And txtPosition_3.enabled Then txtPosition_3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_Sale1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale1.Visible And cboCommittee_Sale1.enabled Then cboCommittee_Sale1.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommittee_Sale2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale2.Visible And cboCommittee_Sale2.enabled Then cboCommittee_Sale2.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommittee_Sale3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_Sale1.Text) = Trim$(cboCommittee_Sale2.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการ และ กรรมการขายทอดตลาดซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale2.Visible And cboCommittee_Sale2.enabled Then cboCommittee_Sale2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_Sale1.Text) = Trim$(cboCommittee_Sale3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการ และ กรรมการขายทอดตลาดซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_Sale2.Text) = Trim$(cboCommittee_Sale3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการขายทอดตลาดซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strCommDup = ""
   If CheckCommitteeMinSaleDup(strCommDup) Then
      Call GetResMsg(0, strCommDup, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
      GoTo BEFORE_EXIT
   ElseIf strCommDup <> "" Then
      Call GetResMsg(0, strCommDup, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min1.Visible And cboCommittee_min1.enabled Then cboCommittee_min1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
' Validate POSITION_SALES[1-3]
   If (Trim$(txtPositionSale1.Text) = "") Then
      Call GetResMsg(0, "โปรดระบุ " + lblPresidentComittee(0).Caption + lblPresidentComittee(1).Caption, "โปรดระบุ ", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPositionSale1.Visible And txtPositionSale1.enabled Then txtPositionSale1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtPositionSale2.Text) = "") Then
      Call GetResMsg(0, "โปรดระบุ" + lblComiitteSales1.Caption + "ที่ 1", "โปรดระบุ ", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPositionSale2.Visible And txtPositionSale2.enabled Then txtPositionSale2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtPositionSale3.Text) = "") Then
      Call GetResMsg(0, "โปรดระบุ" + lblComiitteSales2.Caption + "ที่ 2", "โปรดระบุ ", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPositionSale3.Visible And txtPositionSale3.enabled Then txtPositionSale3.SetFocus
      GoTo BEFORE_EXIT
   End If
' END
   
   
'   If Trim$(mskAuctionTime.Text) <> "__:__" Then
'      If Trim$(Mid$(sMskDate, 3, 1)) = ":" Then
'            mskAuctionTime.Text = sMskDate
'      End If
'      Call GetResMsg(0, GetMsg(Invalid_Data, "ตั้งแต่เวลา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(2) = True
'      stbDeal.Selected(2) = True
'      If mskAuctionTime.Visible And mskAuctionTime.enabled Then mskAuctionTime.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   If MskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date(MskDate(1).Text, False, , "วันที่ประมูล", , False) Then
         mLock.UnlockUI
         stbDetail.Selected(2) = True
         If MskDate(1).enabled Then MskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call cls.AddCombo(cboCommittee_min1)
   Call cls.AddCombo(cboCommittee_min2)
   Call cls.AddCombo(cboCommittee_min3)
            
   Call cls.AddCombo(cboCommittee_Sale1)
   Call cls.AddCombo(cboCommittee_Sale2)
   Call cls.AddCombo(cboCommittee_Sale3)
   
   Call cls.AddCombo(cboDocName1)
   Call cls.AddCombo(cboSignName)
   
   If Not cls.Validate Then
      Validate_Master = False
      GoTo BEFORE_EXIT
   End If
   Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function
Private Function CheckDataInGrid() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim sMsg As String
   Dim sTempDisposalDate As String
   Dim sTempJN5Date As String
   CheckDataInGrid = False
   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
      GoTo BEFORE_EXIT
   End If
   'If mScreenMasterMode.Mode = Edit Then
   '
      For i = 1 To mCArray.ItemCount
         If val(Format_Number(mCArray.data(i, CONST_PRICE_MIN), 2, False)) = 0 Then
            sMsg = "หมายเลขพัสดุ " & mCArray.data(i, CONST_PART_CODE) & ", ยี่ห้อ " & mCArray.data(i, CONST_MAKE_CODE)
            Call GetResMsg(0, sMsg & " ข้อมูลไม่ถูกต้อง ราคาประเมินขั้นต่ำ ต้องมีค่ามากกว่า 0 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            grdEX.Row = i
            If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
            GoTo BEFORE_EXIT
         End If
      Next
   '
      For i = 1 To mCArray.ItemCount
         If MskDate(0).Text <> gConstMskDate Then
            sTempDisposalDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
            sTempJN5Date = Replace(DateDMY2YMD(mCArray.data(i, CONST_JN5DOC_DATE)), "-", "")
            
            If val(sTempJN5Date) > val(sTempDisposalDate) Then
               Call GetResMsg(0, "วันที่ปิดประกาศ ต้องไม่น้อยกว่าวันที่ทำ จน.5 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If MskDate(0).enabled Then MskDate(0).SetFocus
               GoTo BEFORE_EXIT
         End If
         End If
      Next

   'End If
   CheckDataInGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(ErrCode As Long, ByVal pReportCode As String) As Boolean
   On Error GoTo ErrHandle
   Dim clsReport As clsReport
   PrintReport = False
   Set clsReport = New ClsRptEMSF854
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   Call clsReport.AddParam(gUser.ORG_ID, "ORG_ID")
   Call clsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call clsReport.AddParam(Trim$(txtDOC_NO.Text), "DOC_NO")
   Call clsReport.AddParam("E", "SERVICE_OPTION")
   Call clsReport.AddParam("1", "DISPOSAL_METHOD_ID")
   Call clsReport.AddParam(pReportCode, "REPORT_CODE")
   Call clsReport.AddParam(GetServerUserDate(True), "DATETIME")
   If Not clsReport.Previews(ErrCode) Then GoTo BEFORE_EXIT
   PrintReport = True
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim ErrCode As Long
   If Not PrintReport(ErrCode, "EMSF855") Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintMin_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim ErrCode As Long
   If Not PrintReport(ErrCode, "EMSF854") Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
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

Private Sub cmdPrintPayout_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim sDataPayOut As clsPayOut
   Dim mReport As ClsRptEMSF804
   Set mReport = New ClsRptEMSF804
   
   Set sDataPayOut = New clsPayOut
   
   Call initEQPayOut(sDataPayOut, txtDOC_NO.tag)
   
   mReport.C_FORM_NUMBER = "EMSF804"
   
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
'sDataPayOut.Inform = "เรื่อง ขายทอดตลาด รถยนตร์ปิคอัพ"
   Set mReport.SetNoteHeader = sDataPayOut
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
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
Private Sub initEQPayOut(ByRef sDataNoteHeader As clsPayOut, ByRef sCode As String)
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sMskDate As String
   Dim mServiceName As String
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT

   mServiceName = "E8_GetPartBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sDataNoteHeader.Inform = "เรื่อง " & SASDGetValue(gSaSc, rcode, "ANN_SUBJECT")
   sDataNoteHeader.DocNo = SASDGetValue(gSaSc, rcode, "DOC_NO")
   sDataNoteHeader.DocDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   sMskDate = sDataNoteHeader.DocDate
   If sMskDate <> "" Then
      If val(left$(sDataNoteHeader.DocDate, 4)) + 543 > 0 Then
         sDataNoteHeader.DocDay = val(Mid$(sDataNoteHeader.DocDate, 9, 2))
         sDataNoteHeader.DocMonth = LongMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2)))
         sDataNoteHeader.DocYear = val(left$(sDataNoteHeader.DocDate, 4)) + 543
         sDataNoteHeader.DocDate = val(Mid$(sDataNoteHeader.DocDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2))) & " " & val(left$(sDataNoteHeader.DocDate, 4)) + 543
      End If
   End If
   
   sDataNoteHeader.SellObject = SASDGetValue(gSaSc, rcode, "ANN_WISH")
   sDataNoteHeader.Amt = Format_Number(SASDGetValue(gSaSc, rcode, "ANN_ERN_AMT"), 2, True) & ".-"
   sDataNoteHeader.AmtTh = modUtil.ConvertBathtoString(val(SASDGetValue(gSaSc, rcode, "ANN_ERN_AMT")))
   sDataNoteHeader.OrgName = SASDGetValue(gSaSc, rcode, "ANN_SHOW_PLACE")
   sDataNoteHeader.InGovTimeBy = SASDGetValue(gSaSc, rcode, "ANN_SHOW_PLACE_BY")
   sDataNoteHeader.BidDate = SASDGetValue(gSaSc, rcode, "ANN_AUCTION_DATETIME")
   
   sMskDate = sDataNoteHeader.BidDate
   If sMskDate <> "" Then
      If val(left$(sDataNoteHeader.BidDate, 4)) + 543 > 0 Then
         sDataNoteHeader.BidDay = val(Mid$(sDataNoteHeader.BidDate, 9, 2))
         sDataNoteHeader.BidMonth = LongMonthTH(val(Mid$(sDataNoteHeader.BidDate, 6, 2)))
         sDataNoteHeader.BidYear = val(left$(sDataNoteHeader.BidDate, 4)) + 543
         sDataNoteHeader.BidDate = val(Mid$(sDataNoteHeader.BidDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.BidDate, 6, 2))) & " " & val(left$(sDataNoteHeader.BidDate, 4)) + 543
      End If
      sMskDate = Trim$(Mid$(sMskDate, 12, 5))
      If sMskDate <> "" Then
         If Trim$(Mid$(sMskDate, 3, 1)) = ":" Then
            sDataNoteHeader.BidTime = sMskDate
         End If
      End If
   End If

   sDataNoteHeader.BidPlace = SASDGetValue(gSaSc, rcode, "ANN_AUCTION_PLACE")
   sDataNoteHeader.SIGN_NAME = SASDGetValue(gSaSc, rcode, "ANN_SIGN_NAME")
   sDataNoteHeader.SIGN_POS = SASDGetValue(gSaSc, rcode, "ANN_SIGN_POS")
   sDataNoteHeader.ANN_REMARK = SASDGetValue(gSaSc, rcode, "ANN_REMARK")
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub


Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDocNo As String
   Dim ErrCode As Long
   If Not Validate_Master Then GoTo BEFORE_EXIT
   sDocNo = Trim$(txtDOC_NO.Text)
   If mScreenMasterMode.Mode = Add Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   txtDOC_NO.Text = sDocNo
   If Not LoadData(ErrCode, "E", sDocNo) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   If ErrCode <> RET_DATA_NOT_FOUND Then
      Call Check_DocStatus(Trim$(txtYear.tag))
   End If
   Call FillData
   mLock.UnlockUI
   stbDetail.Selected(0) = True
   stbDeal.Selected(0) = True
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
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

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim sDataEQBefDisposal As clsEQBefDisposal
   Dim sDataNoteHeader As clsNoteHeader
   Dim mReport As ClsRptEMSF806
   Set mReport = New ClsRptEMSF806
   
   Set sDataEQBefDisposal = New clsEQBefDisposal
   Set sDataNoteHeader = New clsNoteHeader
   
   Call initPartBefDisposal(sDataEQBefDisposal, sDataNoteHeader, txtDOC_NO.tag)
   
   mReport.C_FORM_NUMBER = "EMSF806"
   
   Dim frm As frmSelectNumType
   Set frm = New frmSelectNumType
   frm.show vbModal
   If Not frm.P_SELECTED Then GoTo BEFORE_EXIT
   mReport.C_THAI_NUMBER = frm.P_NUM_TYPE_THAI
   
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
   Set mReport.SetEQBefDisposal = sDataEQBefDisposal
   Set mReport.SetNoteHeader = sDataNoteHeader
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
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

Private Sub initPartBefDisposal(ByRef sDataEQBefDisposal As clsEQBefDisposal, ByRef sDataNoteHeader As clsNoteHeader, ByRef sCode As String)
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim mServiceName As String
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT

   mServiceName = "E8_GetPartBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sDataNoteHeader.OrgName = SASDGetValue(gSaSc, rcode, "NOTE_ORG_PART") & " " & gUser.Org_Name
   sDataNoteHeader.OrgTel = gUser.Parent_Org_Tel
   sDataNoteHeader.DocNo = SASDGetValue(gSaSc, rcode, "DOC_NO")
   sDataNoteHeader.DocDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   If sDataNoteHeader.DocDate <> "" Then
      If val(left$(sDataNoteHeader.DocDate, 4)) + 543 > 0 Then
         sDataNoteHeader.DocDate = val(Mid$(sDataNoteHeader.DocDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2))) & " " & val(left$(sDataNoteHeader.DocDate, 4)) + 543
      End If
   End If
   sDataEQBefDisposal.NOTE_APPR_PROC_AMT = SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_AMT")
'   sDataNoteHeader.Subject = "รายงานการแทงจำหน่ายครุภัณฑ์สำนักงานเสื่อมสภาพ จำนวน " & sDataEQBefDisposal.NOTE_APPR_PROC_AMT & "รายการ (โดยวิธีตกลงราคา)"
   sDataNoteHeader.Subject = SASDGetValue(gSaSc, rcode, "NOTE_SUBJECT")
   sDataEQBefDisposal.NOTE_INFORM = SASDGetValue(gSaSc, rcode, "NOTE_INFORM")
   sDataEQBefDisposal.NOTE_APPR_DESC = SASDGetValue(gSaSc, rcode, "NOTE_APPR_DESC")
   sDataEQBefDisposal.NOTE_APPR_DATE = SASDGetValue(gSaSc, rcode, "NOTE_APPR_DATE")
   sDataEQBefDisposal.NOTE_APPR_PROC_DESC = SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_DESC")

   If sDataEQBefDisposal.NOTE_APPR_DATE <> "" Then
      If val(left$(sDataEQBefDisposal.NOTE_APPR_DATE, 4)) + 543 > 0 Then
         sDataEQBefDisposal.NOTE_APPR_DATE = val(Mid$(sDataEQBefDisposal.NOTE_APPR_DATE, 9, 2)) & " " & LongMonthTH(val(Mid$(sDataEQBefDisposal.NOTE_APPR_DATE, 6, 2))) & " " & val(left$(sDataEQBefDisposal.NOTE_APPR_DATE, 4)) + 543
      End If
   End If
   sDataEQBefDisposal.NOTE_APPR_PROC_DESC = SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_DESC")
   sDataEQBefDisposal.NOTE_COST_AMT = Format_Number(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT"), 2, True)
   sDataEQBefDisposal.NOTE_COST_AMT_TH = modUtil.ConvertBathtoString(val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")))
   sDataEQBefDisposal.NOTE_BIDDER_NAME = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_NAME")
   If sDataEQBefDisposal.NOTE_BIDDER_NAME = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_NAME = "-"
   End If
   
   sDataEQBefDisposal.NOTE_BIDDER_NO = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_NO")
   If sDataEQBefDisposal.NOTE_BIDDER_NO = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_NO = "-"
   End If
   
   sDataEQBefDisposal.NOTE_BIDDER_MOO = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_MOO")
   If sDataEQBefDisposal.NOTE_BIDDER_MOO = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_MOO = "-"
   End If
   sDataEQBefDisposal.NOTE_BIDDER_ROAD = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_ROAD")
   If sDataEQBefDisposal.NOTE_BIDDER_ROAD = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_ROAD = "-"
   End If
   sDataEQBefDisposal.NOTE_BIDDER_TUMBON = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_TUMBON")
   If sDataEQBefDisposal.NOTE_BIDDER_TUMBON = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_TUMBON = "-"
   End If
   
   sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_AMPHUR")
   If sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = "-"
   End If
   
   sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PROVINCE")
   If sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = "-"
   End If
   
   sDataEQBefDisposal.NOTE_BIDDER_PRICE = Format_Number(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE"), 2, True)
   sDataEQBefDisposal.NOTE_BIDDER_PRICE_TH = modUtil.ConvertBathtoString(val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")))
   
   If val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")) >= val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")) Then
      sDataEQBefDisposal.NOTE_COST_DIFF = "สูงกว่าราคาประเมินขั้นต่ำที่ตั้งไว้ " & Format_Number(val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")) - val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")) & " ", 2, True)
      sDataEQBefDisposal.NOTE_COST_STATE = " บาท (" & sDataEQBefDisposal.NOTE_BIDDER_PRICE & " - " & sDataEQBefDisposal.NOTE_COST_AMT & ") "
   ElseIf val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")) > val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")) Then
      sDataEQBefDisposal.NOTE_COST_DIFF = "ต่ำกว่าราคาประเมินขั้นต่ำที่ตั้งไว้ " & Format_Number(val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")) - val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")) & " ", 2, True)
      sDataEQBefDisposal.NOTE_COST_STATE = " บาท (" & sDataEQBefDisposal.NOTE_COST_AMT & " - " & sDataEQBefDisposal.NOTE_BIDDER_PRICE & ") "
   End If

   sDataEQBefDisposal.SIGN_NAME = SASDGetValue(gSaSc, rcode, "NOTE_SIGN_NAME")
   sDataEQBefDisposal.SIGN_POS = SASDGetValue(gSaSc, rcode, "NOTE_SIGN_POS")

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ShowPopUpDocNo  'หา ครั้งที่ประกาศ
   mLock.UnlockUI
   If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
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

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call PRINT_Tab_Control_TABDEAL
   Call PRINT_Tab_Control_TABDETAIL
    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSS854 Is Nothing Then Set frmEMSS854 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   mScreenMasterMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   Call SETUI
   Call bSetUI(mScreenMasterMode.Mode)
   Call InitGrid
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   cboCommittee_min1.Clone = gCboOfficer
   cboCommittee_min2.Clone = gCboOfficer
   cboCommittee_min3.Clone = gCboOfficer
   cboCommittee_Sale1.Clone = gCboOfficer
   cboCommittee_Sale2.Clone = gCboOfficer
   cboCommittee_Sale3.Clone = gCboOfficer
   cboDocName1.Clone = gCboOfficer
   cboSignName.Clone = gCboOfficer
   cboCommittee_min1.LockLevel = cbsOffice
   cboCommittee_min2.LockLevel = cbsOffice
   cboCommittee_min3.LockLevel = cbsOffice
   cboCommittee_Sale1.LockLevel = cbsOffice
   cboCommittee_Sale2.LockLevel = cbsOffice
   cboCommittee_Sale3.LockLevel = cbsOffice
   cboDocName1.LockLevel = cbsOffice
   cboSignName.LockLevel = cbsOffice
   Call setTab
   stbDeal.Selected(0) = True
   stbDeal.Visible = False
   stbDetail.Selected(0) = True
   stbDetail.Visible = True
      If Not modCombo.LoadDataCboProvince(cboConPrv, mConPrv(), True) Then GoTo BEFORE_EXIT
   
   frmGrid.Visible = True
   frmGov.Visible = False
   frmComitte.Visible = False
   
   frmGrid.BackColor = COLOR_TAB_PANEL
   frmGov.BackColor = COLOR_TAB_PANEL
   frmComitte.BackColor = COLOR_TAB_PANEL
   frmDoc.BackColor = COLOR_TAB_PANEL
   Frame2.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL
   Frame5.BackColor = COLOR_TAB_PANEL
   Frame6.BackColor = COLOR_TAB_PANEL
   chkCancelDetail.BackColor = COLOR_TAB_PANEL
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

Private Sub setTab()
   stbDetail.AddMenu ("รายละเอียดพัสดุ")
   stbDetail.AddMenu ("รายชื่อคณะกรรมการ")
   stbDetail.AddMenu ("รายละเอียดประกาศขายทอดตลาด")
   stbDetail.ShowMenu
   stbDeal.AddMenu ("รายละเอียดเครื่องจักรกล")
   stbDeal.AddMenu ("รายชื่อคณะกรรมการ")
   stbDeal.AddMenu ("บันทึกข้อความตกลงราคา")
   stbDeal.ShowMenu
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind(0).tag = gE8_CMD_SERACH
   cmdPrintMin.tag = gE8_CMD_PRINT & "-EMSF854"
   cmdPrint.tag = gE8_CMD_PRINT & "-EMSF855"
   cmdPrintPayout.tag = gE8_CMD_PRINT & "-EMSF804"
   cmdSaveDetail.tag = gE8_CMD_PRINT & "-EMSF806"
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub SETUI()
   On Error GoTo ErrHandle
'   fraMain.Top = MAIN_TOP: fraMain.Width = MAIN_WIDTH
'   fraMain.Height = MAIN_HEIGHT: fraMain.Left = MAIN_LEFT
'
'   ShapeBackGround.Top = SHAPE_TOP: ShapeBackGround.Width = SHAPE_WIDTH
'   ShapeBackGround.Height = SHAPE_HEIGHT: ShapeBackGround.Left = SHAPE_LEFT
   
'   frmGrid.BorderStyle = 0: fra_User.BorderStyle = 0
   
   'fra_1.Top = FRA_CONTROL_TOP: fra_1.Width = FRA_CONTROL_WIDTH
   'fra_1.Height = FRA_CONTROL_HEIGHT: fra_1.Left = FRA_CONTROL_LEFT
   
   
'   frmGrid.Top = FRA_CONTROL_TOP: frmGrid.Width = FRA_CONTROL_WIDTH
'   frmGrid.Height = FRA_CONTROL_HEIGHT: frmGrid.Left = FRA_CONTROL_LEFT
'
'   fraButtom.Top = FBUTTOM_TOP: fraButtom.Height = FBUTTOM_HEIGHT
'   fraButtom.Width = FBUTTOM_WIDTH: fraButtom.Left = FBUTTOM_LEFT
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim colNew As JSColumn
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่จน.5", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยีห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PART_DISPOSAL_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PART_DISPOSAL_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลที่ยกเลิก", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CANCEL_ANN_FLAG", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5DOC_DATE", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 18
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   grdEX.AllowDelete = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle
   Dim UI As control
   Dim sBlank As String
   sBlank = ""
      Select Case enScrMode
      Case Enum_ScrMode.Initial
         
         cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
         cmdSave.Visible = False: cmdSave.enabled = False
         cmdCancel.Visible = False: cmdCancel.enabled = False
         cmdExit.Visible = True: cmdExit.enabled = True
         cmdPrint.Visible = False: cmdPrint.enabled = False
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDOC_NO.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
               If UI.name = txtCANCEL_ANN_REASONALL.name Or UI.name = txtCANCEL_ANN_REASON.name Then
                     UI.Locked = True
                     UI.Text = ""
                  End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               If UI.name = "MskDate" Then
                  UI.Text = gConstMskDate
               End If
               If UI.name = "mskAuctionTime" Then
                     UI.Text = "__:__"
                  End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdSearch.name Then
                  UI.enabled = cBoolTag(UI.tag)
               ElseIf UI.name = cmdExit.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 0 Then
                     UI.enabled = cBoolTag(UI.tag)   'True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
           'PENG 26/11/2553 CBOSELECT COMMITTEE
            ElseIf TypeOf UI Is ComboSelect Then
                     UI.enabled = False
                     UI.Text = sBlank
            ElseIf TypeOf UI Is CheckBox Then
                        UI.enabled = False
                        UI.value = 0
                        UI.tag = ""
            End If
         Next
         
         lblDocStatus.Caption = ""
         
      Case Enum_ScrMode.Add
                  
         cmdAdd.Visible = True: cmdAdd.enabled = False
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = False: cmdSearch.enabled = False
         cmdSave.Visible = True: cmdSave.enabled = True
         cmdCancel.Visible = True: cmdCancel.enabled = True
         cmdExit.Visible = False: cmdExit.enabled = False
         cmdPrint.Visible = False: cmdPrint.enabled = False
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
                  
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name And _
                  UI.name <> txtUpdate_User.name And UI.name <> txtUpdate_DateTime.name And _
                  UI.name <> txtPart_Code.name And UI.name <> txtLast_Sale_Price.name And UI.name <> txtPart_Name.name And _
                  UI.name <> txtPrice_Sale.name And UI.name <> txtTotPriceSale.name And UI.name <> txtCurrent_Price.name And UI.name <> txtPrice_Min.name Then
                     UI.Locked = False
                     UI.TabStop = True
                     UI.Text = ""
                     UI.tag = ""
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
               If UI.name = txtCANCEL_ANN_REASONALL.name Or UI.name = txtCANCEL_ANN_REASON.name Then
                     UI.enabled = False
                     UI.Locked = True
                     UI.Text = ""
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = "MskDate" Then
                  UI.enabled = True
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  UI.enabled = False
               Else
                  UI.enabled = False
               End If
            'PENG 26/11/2553 CBOSELECT COMMITTEE
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.enabled = True
                  UI.Text = sBlank
            ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = False
                  UI.value = 0
            End If
         Next
         
         lblDocStatus.Caption = ""
         
      Case Enum_ScrMode.Edit
         cmdAdd.Visible = False: cmdAdd.enabled = False
         cmdEdit.Visible = True: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = False: cmdSearch.enabled = False
         cmdSave.Visible = True: cmdSave.enabled = True
         cmdCancel.Visible = True: cmdCancel.enabled = True
         cmdExit.Visible = False: cmdExit.enabled = False
         cmdPrint.Visible = False: cmdPrint.enabled = False
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name And _
                  UI.name <> txtUpdate_User.name And UI.name <> txtUpdate_DateTime.name And _
                  UI.name <> txtPart_Code.name And UI.name <> txtLast_Sale_Price.name And UI.name <> txtPart_Name.name And _
                  UI.name <> txtPrice_Sale.name And UI.name <> txtTotPriceSale.name And UI.name <> txtCurrent_Price.name And UI.name <> txtYear.name Then
                     UI.Locked = False
                     UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
               If UI.name = txtCANCEL_ANN_REASONALL.name Or UI.name = txtCANCEL_ANN_REASON.name Then
                     UI.Locked = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = "MskDate" Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 1 Then
                     UI.enabled = True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            'PENG 26/11/2553 CBOSELECT COMMITTEE
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.enabled = True
            ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = True
            End If
         Next
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub grdEX_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mScreenDetailMode.Mode <> Add Then
      Call FillData
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mScreenDetailMode.Mode <> Add Then
      Call FillData
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optBidType_Click(Index As Integer)
   If Index = 1 Then
      stbDetail.Selected(0) = True
      stbDetail.Visible = False
      stbDeal.Selected(0) = True
      stbDeal.Visible = True
      lblStampDate.Caption = "วันที่บันทึกข้อความ"
      lblDocNo.Caption = "เลขที่บันทึกข้อความ"
   Else
      stbDetail.Selected(0) = True
      stbDetail.Visible = True
      stbDeal.Selected(0) = True
      stbDeal.Visible = False
      lblStampDate.Caption = "วันที่ปิดประกาศ "
      lblDocNo.Caption = "เลขที่ประกาศ "
   End If
      Me.frmGrid.Visible = True
      Me.frmComitte.Visible = False
      Me.frmDoc.Visible = False
      Call ReplaceData
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
   On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDeal_Click(Index As Integer)
   On Error GoTo ErrHandle
      If Not mLock.LockUI Then
         Exit Sub
      End If
      Select Case Index
         Case 0
            Me.frmGrid.Visible = False
            Me.frmComitte.Visible = False
            Me.frmGov.Visible = False
            Me.frmDoc.Visible = False
            Me.frmGrid.Visible = True
         Case 1
            Me.frmGrid.Visible = False
            Me.frmComitte.Visible = False
            Me.frmGov.Visible = False
            Me.frmDoc.Visible = False
            Me.frmComitte.Visible = True
         Case 2
            Me.frmGrid.Visible = False
            Me.frmComitte.Visible = False
            Me.frmGov.Visible = False
            Me.frmDoc.Visible = False
            Me.frmGov.Visible = True
            Me.MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
            Me.txtDescAdderss.Text = gUser.Org_Name
            Me.txtTel.Text = gUser.Parent_Org_Tel
            Me.MskAddress.enabled = False
      End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub stbDetail_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmGrid.Visible = True
      Case 1
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmComitte.Visible = True
      Case 2
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmDoc.Visible = True
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDoc_No_Change()
   On Error GoTo ErrHandle
   If mScreenMasterMode.Mode = Initial Then
       Call bSetUI(mScreenMasterMode.Mode)
       If mCArray.ItemCount > 0 Then
         Call mCArray.Clear
         Call mCGridEx.Rebind
       End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDOC_NO)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sCode As String
   Dim ErrCode As Long
   If KeyCode = vbKeyReturn Then
      If mScreenMasterMode.Mode = Initial Then
         If Trim$(txtDOC_NO.Text) = "" Then
            'SendKeys "{TAB}"
         Else
            If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
               Call ShowMsgbox_NoPermission(TITLE_NAME)
               GoTo BEFORE_EXIT
            End If
            Call bSetUI(mScreenMasterMode.Mode)
            sCode = Trim$(txtDOC_NO.Text)
            If Not LoadData(ErrCode, "E", sCode) Then GoTo BEFORE_EXIT
               Call Chk_Enable_Master(ErrCode)
               If ErrCode <> RET_DATA_NOT_FOUND Then
                  Call Check_DocStatus(Trim$(txtYear.tag))
               End If
               Call FillData
         End If
      Else
         'SendKeys "{TAB}"
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_Min1_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPosition_1)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_Min1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_Min2_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPosition_2)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_Min2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_Min3_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPosition_3)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_Min3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_Min_GotFocus()
   On Error GoTo ErrHandle
   Call SetReplaceFormatNumberTextBox(txtPrice_Min, 2, False)
   Call SetHighLightTextBox(txtPrice_Min)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Min_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_Min_LostFocus()
   On Error GoTo ErrHandle
   Call SetReplaceFormatNumberTextBox(txtPrice_Min, 2, True)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Min_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function get_optBidType() As String
   If optBidType(0).value Then get_optBidType = "1"
   If optBidType(1).value Then get_optBidType = "2"
End Function

Private Function Insert_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim i As Long, lngRowCount As Long
   Dim mServiceName As String
   Dim in_Org_ID As String, in_BUDGET_TYPE As String
   Dim in_DISPOSAL_METHOD_ID As String, in_DOC_NO As String
   Dim in_DOC_DATE As String, in_BUDGET_YEAR As String
   Dim in_P126_DOC_NO As String, in_P126_DOC_DATE As String
   Dim in_BIDDER_NAME As String, in_BIDDER_CARD_ID As String
   Dim in_BIDDER_COMPANY As String, in_BIDDER_COMP_NO As String
   Dim in_REMARK As String, in_TOTAL_PRICE As String
   Dim in_COMMITTEE_MIN1 As String, in_COMMITTEE_MIN2 As String
   Dim in_COMMITTEE_MIN3 As String, in_COMMITTEE_SALES1 As String
   Dim in_COMMITTEE_SALES2 As String, in_COMMITTEE_SALES3 As String
   Dim in_RESULT_DOC_NO As String, in_RESULT_DOC_DATE As String
   Dim in_USER_NAME As String
   Dim in_JN5_D_ID As String, in_PRICE_MIN As String
   Dim in_PRICE_SALES As String
   Dim sDetailThai As String
   Dim in_POSITION_MIN1 As String, in_POSITION_MIN2 As String
   Dim in_POSITION_MIN3 As String
   ' KACHANBADIN ADD FIELD 15/12/2553
   Dim in_BID_TYPE As String
   Dim in_ANN_SUBJECT As String
   Dim in_ANN_WISH As String
   Dim in_ANN_ERN_AMT As String
   Dim in_ANN_SHOW_PLACE As String
   Dim in_ANN_SHOW_PLACE_BY As String
   Dim in_ANN_AUCTION_PLACE As String
   Dim in_ANN_AUCTION_DATETIME As String
   Dim in_ANN_SIGN_NAME As String
   Dim in_ANN_SIGN_POS As String
   Dim in_ANN_REMARK As String
   Dim in_NOTE_ORG_PART As String
   Dim in_NOTE_SUBJECT As String
   Dim in_NOTE_INFORM As String
   Dim in_NOTE_APPR_DESC As String
   Dim in_NOTE_APPR_DATE As String
   Dim in_NOTE_APPR_PROC_DESC As String
   Dim in_NOTE_APPR_PROC_AMT As String
   Dim in_NOTE_COST_AMT As String
   Dim in_NOTE_BIDDER_NAME As String
   Dim in_NOTE_BIDDER_NO As String
   Dim in_NOTE_BIDDER_MOO As String
   Dim in_NOTE_BIDDER_ROAD As String
   Dim in_NOTE_BIDDER_TUMBON As String
   Dim in_NOTE_BIDDER_AMPHUR As String
   Dim in_NOTE_BIDDER_PROVINCE As String
   Dim in_NOTE_BIDDER_PRICE As String
   Dim in_NOTE_SIGN_NAME As String
   Dim in_NOTE_SIGN_POS As String

   Dim in_POSITION_SALES1 As String
   Dim in_POSITION_SALES2 As String
   Dim in_POSITION_SALES3 As String

   Insert_ToDB = False

   in_Org_ID = gUser.ORG_ID
   in_BUDGET_TYPE = gCurrBudgetType
   in_DISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   in_DOC_NO = Trim$(txtDOC_NO.Text)
   in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_BID_TYPE = get_optBidType()

   'รายชื่อคณะกรรมการ
   in_COMMITTEE_MIN1 = Trim$(cboCommittee_min1.Text)
   in_COMMITTEE_MIN2 = Trim$(cboCommittee_min2.Text)
   in_COMMITTEE_MIN3 = Trim$(cboCommittee_min3.Text)
   in_POSITION_MIN1 = Trim$(txtPosition_1.Text)
   in_POSITION_MIN2 = Trim$(txtPosition_2.Text)
   in_POSITION_MIN3 = Trim$(txtPosition_3.Text)

   in_COMMITTEE_SALES1 = Trim$(cboCommittee_Sale1.Text)
   in_COMMITTEE_SALES2 = Trim$(cboCommittee_Sale2.Text)
   in_COMMITTEE_SALES3 = Trim$(cboCommittee_Sale3.Text)
   in_POSITION_SALES1 = Trim$(txtPositionSale1.Text)
   in_POSITION_SALES2 = Trim$(txtPositionSale2.Text)
   in_POSITION_SALES3 = Trim$(txtPositionSale3.Text)

   'รายละเอียดประกาศขายทอดตลาด
   in_ANN_SUBJECT = Trim$(txtAnnSubject.Text)
   in_ANN_WISH = Trim$(txtAnnWish.Text)
   in_ANN_ERN_AMT = Format_Number(Trim$(txtAnnErnAmt.Text), 2, False)
   in_ANN_SHOW_PLACE = Trim$(txtAnnShowPlace.Text)
   in_ANN_SHOW_PLACE_BY = Trim$(txtAnnShowPlaceby.Text)
   in_ANN_AUCTION_PLACE = Trim$(txtAnnAuctionPlace.Text)
   If MskDate(1).Text <> gConstMskDate Then
      If Validate_Date(MskDate(1).Text, True, , "ประมูลในวันที่", True, False) Then
         in_ANN_AUCTION_DATETIME = DateDMY2YMD(MskDate(1).Text) & " " & Replace(mskAuctionTime.Text, "_", "0") & ":00"
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_ANN_SIGN_NAME = Trim$(cboDocName1.Text)
   in_ANN_SIGN_POS = Trim$(txtPostionDonName1.Text)
   in_ANN_REMARK = Trim$(txtAnnRemark.Text)

   'บันทึกข้อความตกลงราคา
   in_NOTE_ORG_PART = Trim$(txtSubGov.Text)
   in_NOTE_SUBJECT = Trim$(txtSubject.Text)
   in_NOTE_INFORM = Trim$(txtInform.Text)
   in_NOTE_APPR_DESC = Trim$(txtFollowApporve.Text)
   If MskDate(4).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(4), "ลงวันที่", True) Then
         in_NOTE_APPR_DATE = DateDMY2YMD(MskDate(4).Text)
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_NOTE_APPR_PROC_DESC = Trim$(txtApprove.Text)
   in_NOTE_APPR_PROC_AMT = Format_Number(Trim$(txtAppAmountDetail.Text), 0, False)
   in_NOTE_COST_AMT = Format_Number(Trim$(txtComEstimateAmt.Text), 2, False)
   in_NOTE_BIDDER_NAME = Trim$(txtResualt.Text)
   in_NOTE_BIDDER_NO = Trim$(txtAddNo.Text)
   in_NOTE_BIDDER_MOO = Trim$(txtMoo.Text)
   in_NOTE_BIDDER_ROAD = Trim$(txtRoad.Text)
   in_NOTE_BIDDER_TUMBON = Trim$(txtTumbon.Text)
   in_NOTE_BIDDER_AMPHUR = Trim$(txtDistinct.Text)
   in_NOTE_BIDDER_PROVINCE = Trim$(cboConPrv.Text)
   in_NOTE_BIDDER_PRICE = Format_Number(Trim$(txtSendPrice.Text), 2, False)
   in_NOTE_SIGN_NAME = Trim$(cboSignName.Text)
   in_NOTE_SIGN_POS = Trim$(txtSignPos.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", in_BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN1", in_COMMITTEE_MIN1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN2", in_COMMITTEE_MIN2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN3", in_COMMITTEE_MIN3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES1", in_COMMITTEE_SALES1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES2", in_COMMITTEE_SALES2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES3", in_COMMITTEE_SALES3) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES1", in_POSITION_SALES1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES2", in_POSITION_SALES2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES3", in_POSITION_SALES3) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN1", in_POSITION_MIN1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN2", in_POSITION_MIN2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN3", in_POSITION_MIN3) Then GoTo BEFORE_EXIT
   ' KACHANBADIN ADD FIELD 16/12/2553
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BID_TYPE", in_BID_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SUBJECT", in_ANN_SUBJECT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_WISH", in_ANN_WISH) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_ERN_AMT", in_ANN_ERN_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SHOW_PLACE", in_ANN_SHOW_PLACE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SHOW_PLACE_BY", in_ANN_SHOW_PLACE_BY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_AUCTION_PLACE", in_ANN_AUCTION_PLACE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_AUCTION_DATETIME", in_ANN_AUCTION_DATETIME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SIGN_NAME", in_ANN_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SIGN_POS", in_ANN_SIGN_POS) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_REMARK", in_ANN_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_ORG_PART", in_NOTE_ORG_PART) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SUBJECT", in_NOTE_SUBJECT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_INFORM", in_NOTE_INFORM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_DESC", in_NOTE_APPR_DESC) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_DATE", in_NOTE_APPR_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_PROC_DESC", in_NOTE_APPR_PROC_DESC) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_PROC_AMT", in_NOTE_APPR_PROC_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_COST_AMT", in_NOTE_COST_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_NAME", in_NOTE_BIDDER_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_NO", in_NOTE_BIDDER_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_MOO", in_NOTE_BIDDER_MOO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_ROAD", in_NOTE_BIDDER_ROAD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_TUMBON", in_NOTE_BIDDER_TUMBON) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_AMPHUR", in_NOTE_BIDDER_AMPHUR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_PROVINCE", in_NOTE_BIDDER_PROVINCE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_PRICE", in_NOTE_BIDDER_PRICE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SIGN_NAME", in_NOTE_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SIGN_POS", in_NOTE_SIGN_POS) Then GoTo BEFORE_EXIT
   'ROW_COUNT
   lngRowCount = 0
   For i = 1 To mCArray.ItemCount
      in_JN5_D_ID = Trim$(mCArray.data(i, CONST_JN5_D_ID))
      in_PRICE_MIN = Format_Number(Trim$(mCArray.data(i, CONST_PRICE_MIN)), 2, False)
      in_PRICE_SALES = "0.00"

      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_D_ID", in_JN5_D_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRICE_MIN", in_PRICE_MIN, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRICE_SALES", in_PRICE_SALES, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
      mServiceName = "E8_InsPartBefDisposal"
      If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
      If rcode <= 0 Then
         Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
         Call EndProgram
         GoTo BEFORE_EXIT
      End If
      sData = gSaSc.SASDGetValue(rcode, RET_CODE)
      If val(sData) = RET_DUPLICATE_DATA Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDetailThai), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      sDetailThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
      If Len(sDetailThai) > 0 Then
         gDetail = sData
         MsgBox sDetailThai, vbExclamation
         GoTo BEFORE_EXIT
      End If
      Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   Insert_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String, sDetailThai As String
   Dim in_PART_DISPOSAL_ID As String
   Dim mServiceName As String
   Delete_ToDB = False
   in_PART_DISPOSAL_ID = Trim$(txtDOC_NO.tag)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", in_PART_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   mServiceName = "E8_DelPartBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_INVALID_PRECONDITION Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sDetailThai), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
    ElseIf val(sData) = RET_DUPLICATE_DATA Then
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(0, sDetailThai, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_ERROR_CUSTOM Then
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call MsgBox(sDetailThai, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   Delete_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function get_DocStatus() As String
   If chkCancelAll.value = 1 Then
      get_DocStatus = DOC_STATUS_CANCEL_NOTICE
   Else
      get_DocStatus = DOC_STATUS_NOTICE
   End If
End Function

Private Sub chkCancelAll_Click()
   If chkCancelAll.value = 1 Then
      txtCANCEL_ANN_REASONALL.enabled = True
   Else
      txtCANCEL_ANN_REASONALL.enabled = False
      txtCANCEL_ANN_REASONALL.Text = ""
   End If
End Sub

Private Sub chkCancelDetail_Click()
   If Me.chkCancelDetail.value = 1 Then
      Me.txtCANCEL_ANN_REASON.enabled = True
   Else
       Me.txtCANCEL_ANN_REASON.enabled = False
       txtCANCEL_ANN_REASON.Text = ""
   End If
End Sub

Private Function Update_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String, sDetailThai As String
   Dim in_PART_DISPOSAL_ID As String, in_BUDGET_TYPE As String
   Dim in_DISPOSAL_METHOD_ID As String, in_DOC_NO As String
   Dim in_DOC_DATE As String, in_BUDGET_YEAR As String
   Dim in_P126_DOC_NO As String, in_P126_DOC_DATE As String
   Dim in_BIDDER_NAME As String, in_BIDDER_CARD_ID As String
   Dim in_BIDDER_COMPANY As String, in_BIDDER_COMP_NO As String
   Dim in_REMARK As String, in_TOTAL_PRICE As String
   Dim in_COMMITTEE_MIN1 As String, in_COMMITTEE_MIN2 As String
   Dim in_COMMITTEE_MIN3 As String, in_COMMITTEE_SALES1 As String
   Dim in_COMMITTEE_SALES2 As String, in_COMMITTEE_SALES3 As String
   Dim in_RESULT_DOC_NO As String, in_RESULT_DOC_DATE As String
   Dim in_USER_NAME As String
   Dim in_JN5_D_ID As String, in_PRICE_MIN As String
   Dim in_PRICE_SALES  As String
   Dim i As Long, lngRowCount As Long
   Dim mServiceName As String
   Dim in_POSITION_MIN1 As String, in_POSITION_MIN2 As String
   Dim in_POSITION_MIN3 As String
   ' KACHANBADIN ADD FIELD 16/12/2553
   Dim in_BID_TYPE As String
   Dim in_ANN_SUBJECT As String
   Dim in_ANN_WISH As String
   Dim in_ANN_ERN_AMT As String
   Dim in_ANN_SHOW_PLACE As String
   Dim in_ANN_SHOW_PLACE_BY As String
   Dim in_ANN_AUCTION_PLACE As String
   Dim in_ANN_AUCTION_DATETIME As String
   Dim in_ANN_SIGN_NAME As String
   Dim in_ANN_SIGN_POS As String
   Dim in_ANN_REMARK As String
   Dim in_NOTE_ORG_PART As String
   Dim in_NOTE_SUBJECT As String
   Dim in_NOTE_INFORM As String
   Dim in_NOTE_APPR_DESC As String
   Dim in_NOTE_APPR_DATE As String
   Dim in_NOTE_APPR_PROC_DESC As String
   Dim in_NOTE_APPR_PROC_AMT As String
   Dim in_NOTE_COST_AMT As String
   Dim in_NOTE_BIDDER_NAME As String
   Dim in_NOTE_BIDDER_NO As String
   Dim in_NOTE_BIDDER_MOO As String
   Dim in_NOTE_BIDDER_ROAD As String
   Dim in_NOTE_BIDDER_TUMBON As String
   Dim in_NOTE_BIDDER_AMPHUR As String
   Dim in_NOTE_BIDDER_PROVINCE As String
   Dim in_NOTE_BIDDER_PRICE As String
   Dim in_NOTE_SIGN_NAME As String
   Dim in_NOTE_SIGN_POS As String
   Dim in_CANCEL_ANN_REASON As String
   Dim in_DOC_STATUS As String
   Dim in_CANCEL_ANN_FLAG As String

   Dim in_POSITION_SALES1 As String
   Dim in_POSITION_SALES2 As String
   Dim in_POSITION_SALES3 As String

   Update_ToDB = False

   in_PART_DISPOSAL_ID = Trim$(txtDOC_NO.tag)
   in_DISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   in_DOC_NO = Trim$(txtDOC_NO.Text)
   in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_BID_TYPE = get_optBidType()

   'รายชื่อคณะกรรมการ
   in_COMMITTEE_MIN1 = Trim$(cboCommittee_min1.Text)
   in_COMMITTEE_MIN2 = Trim$(cboCommittee_min2.Text)
   in_COMMITTEE_MIN3 = Trim$(cboCommittee_min3.Text)
   in_COMMITTEE_SALES1 = Trim$(cboCommittee_Sale1.Text)
   in_COMMITTEE_SALES2 = Trim$(cboCommittee_Sale2.Text)
   in_COMMITTEE_SALES3 = Trim$(cboCommittee_Sale3.Text)

   in_POSITION_SALES1 = Trim$(txtPositionSale1.Text)
   in_POSITION_SALES2 = Trim$(txtPositionSale2.Text)
   in_POSITION_SALES3 = Trim$(txtPositionSale3.Text)

   in_POSITION_MIN1 = Trim$(txtPosition_1.Text)
   in_POSITION_MIN2 = Trim$(txtPosition_2.Text)
   in_POSITION_MIN3 = Trim$(txtPosition_3.Text)

   'รายละเอียดประกาศขายทอดตลาด
   in_ANN_SUBJECT = Trim$(txtAnnSubject.Text)
   in_ANN_WISH = Trim$(txtAnnWish.Text)
   in_ANN_ERN_AMT = Format_Number(Trim$(txtAnnErnAmt.Text), 2, False)
   in_ANN_SHOW_PLACE = Trim$(txtAnnShowPlace.Text)
   in_ANN_SHOW_PLACE_BY = Trim$(txtAnnShowPlaceby.Text)
   in_ANN_AUCTION_PLACE = Trim$(txtAnnAuctionPlace.Text)
   If MskDate(1).Text <> gConstMskDate Then
      If Validate_Date(MskDate(1).Text, True, , "ประมูลในวันที่", True, False) Then
         in_ANN_AUCTION_DATETIME = DateDMY2YMD(MskDate(1).Text) & " " & Replace(mskAuctionTime.Text, "_", "0") & ":00"
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_ANN_SIGN_NAME = Trim$(cboDocName1.Text)
   in_ANN_SIGN_POS = Trim$(txtPostionDonName1.Text)
   in_ANN_REMARK = Trim$(txtAnnRemark.Text)

   'บันทึกข้อความตกลงราคา
   in_NOTE_ORG_PART = Trim$(txtSubGov.Text)
   in_NOTE_SUBJECT = Trim$(txtSubject.Text)
   in_NOTE_INFORM = Trim$(txtInform.Text)
   in_NOTE_APPR_DESC = Trim$(txtFollowApporve.Text)
   If MskDate(4).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(4), "ลงวันที่", True) Then
         in_NOTE_APPR_DATE = DateDMY2YMD(MskDate(4).Text)
      Else
         GoTo BEFORE_EXIT
      End If
   End If

   in_NOTE_APPR_PROC_DESC = Trim$(txtApprove.Text)
   in_NOTE_APPR_PROC_AMT = Format_Number(Trim$(txtAppAmountDetail.Text), 0, False)
   in_NOTE_COST_AMT = Format_Number(Trim$(txtComEstimateAmt.Text), 2, False)
   in_NOTE_BIDDER_NAME = Trim$(txtResualt.Text)
   in_NOTE_BIDDER_NO = Trim$(txtAddNo.Text)
   in_NOTE_BIDDER_MOO = Trim$(txtMoo.Text)
   in_NOTE_BIDDER_ROAD = Trim$(txtRoad.Text)
   in_NOTE_BIDDER_TUMBON = Trim$(txtTumbon.Text)
   in_NOTE_BIDDER_AMPHUR = Trim$(txtDistinct.Text)
   in_NOTE_BIDDER_PROVINCE = Trim$(cboConPrv.Text)
   in_NOTE_BIDDER_PRICE = Format_Number(Trim$(txtSendPrice.Text), 2, False)
   in_NOTE_SIGN_NAME = Trim$(cboSignName.Text)
   in_NOTE_SIGN_POS = Trim$(txtSignPos.Text)

   in_DOC_STATUS = get_DocStatus()
   in_CANCEL_ANN_REASON = txtCANCEL_ANN_REASONALL.Text

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", in_PART_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN1", in_COMMITTEE_MIN1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN2", in_COMMITTEE_MIN2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN3", in_COMMITTEE_MIN3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES1", in_COMMITTEE_SALES1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES2", in_COMMITTEE_SALES2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES3", in_COMMITTEE_SALES3) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES1", in_POSITION_SALES1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES2", in_POSITION_SALES2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES3", in_POSITION_SALES3) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN1", in_POSITION_MIN1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN2", in_POSITION_MIN2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN3", in_POSITION_MIN3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BID_TYPE", in_BID_TYPE) Then GoTo BEFORE_EXIT
      ' KACHANBADIN ADD FIELD 16/12/2553
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SUBJECT", in_ANN_SUBJECT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_WISH", in_ANN_WISH) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_ERN_AMT", in_ANN_ERN_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SHOW_PLACE", in_ANN_SHOW_PLACE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SHOW_PLACE_BY", in_ANN_SHOW_PLACE_BY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_AUCTION_PLACE", in_ANN_AUCTION_PLACE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_AUCTION_DATETIME", in_ANN_AUCTION_DATETIME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SIGN_NAME", in_ANN_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SIGN_POS", in_ANN_SIGN_POS) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_REMARK", in_ANN_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_ORG_PART", in_NOTE_ORG_PART) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SUBJECT", in_NOTE_SUBJECT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_INFORM", in_NOTE_INFORM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_DESC", in_NOTE_APPR_DESC) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_DATE", in_NOTE_APPR_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_PROC_DESC", in_NOTE_APPR_PROC_DESC) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_PROC_AMT", in_NOTE_APPR_PROC_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_COST_AMT", in_NOTE_COST_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_NAME", in_NOTE_BIDDER_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_NO", in_NOTE_BIDDER_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_MOO", in_NOTE_BIDDER_MOO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_ROAD", in_NOTE_BIDDER_ROAD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_TUMBON", in_NOTE_BIDDER_TUMBON) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_AMPHUR", in_NOTE_BIDDER_AMPHUR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_PROVINCE", in_NOTE_BIDDER_PROVINCE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_PRICE", in_NOTE_BIDDER_PRICE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SIGN_NAME", in_NOTE_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SIGN_POS", in_NOTE_SIGN_POS) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "CANCEL_ANN_REASON", in_CANCEL_ANN_REASON) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_STATUS", in_DOC_STATUS) Then GoTo BEFORE_EXIT
'ROW_COUNT
   lngRowCount = 0
   For i = 1 To mCArray.ItemCount
      in_JN5_D_ID = Trim$(mCArray.data(i, CONST_JN5_D_ID))
      in_PRICE_MIN = Format_Number(Trim$(mCArray.data(i, CONST_PRICE_MIN)), 2, False)
      in_PRICE_SALES = "0.00"
      in_CANCEL_ANN_REASON = Trim$(mCArray.data(i, CONST_CANCEL_ANN_REASON))
      in_CANCEL_ANN_FLAG = Trim$(mCArray.data(i, CONST_CANCEL_ANN_FLAG))

      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_D_ID", in_JN5_D_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRICE_MIN", in_PRICE_MIN, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRICE_SALES", in_PRICE_SALES, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "CANCEL_ANN_FLAG", in_CANCEL_ANN_FLAG, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "CANCEL_ANN_REASON", in_CANCEL_ANN_REASON, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   mServiceName = "E8_UpdPartBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DUPLICATE_DATA Or val(sData) = RET_INVALID_PRECONDITION Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, sDetailThai, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      sDetailThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
      If Len(sDetailThai) > 0 Then
         gDetail = sData
         MsgBox sDetailThai, vbExclamation
         GoTo BEFORE_EXIT
      End If
      Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   Update_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function LoadData(ByRef ErrCode As Long, ByVal sServiceType As String, sCode As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim sFlag As String, sMskDate As String
   Dim sUsrCreate As String, sUsrCreateDate As String
   Dim sUsrUpdate As String, sUsrUpdateDate As String
   Dim mServiceName As String
   Dim sDOC_STATUS As String
   Dim i As Long
   LoadData = False
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
   If sServiceType = "S" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   End If
   mServiceName = "E8_GetPartBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      LoadData = True
      ErrCode = RET_DATA_NOT_FOUND
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   sDOC_STATUS = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   txtCANCEL_ANN_REASONALL.Text = SASDGetValue(gSaSc, rcode, "CANCEL_ANN_REASON_H")
   If sDOC_STATUS = CONST_O Then
      chkCancelAll.value = 0
   ElseIf sDOC_STATUS = CONST_W Then
      chkCancelAll.value = 1
   End If
   txtDOC_NO.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   txtDOC_NO.tag = SASDGetValue(gSaSc, rcode, "PART_DISPOSAL_ID")
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   txtYear.tag = Trim$(sDOC_STATUS)
   sMskDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   If sMskDate <> "" Then
      MskDate(0).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(0).Text = gConstMskDate
   End If
   cboCommittee_min1.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN1")
   cboCommittee_min2.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN2")
   cboCommittee_min3.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN3")
   cboCommittee_Sale1.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_SALES1")
   cboCommittee_Sale2.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_SALES2")
   cboCommittee_Sale3.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_SALES3")
   
   txtPositionSale1.Text = SASDGetValue(gSaSc, rcode, "POSITION_SALES1")
   txtPositionSale2.Text = SASDGetValue(gSaSc, rcode, "POSITION_SALES2")
   txtPositionSale3.Text = SASDGetValue(gSaSc, rcode, "POSITION_SALES3")
   
   txtPosition_1.Text = SASDGetValue(gSaSc, rcode, "POSITION_MIN1")
   txtPosition_2.Text = SASDGetValue(gSaSc, rcode, "POSITION_MIN2")
   txtPosition_3.Text = SASDGetValue(gSaSc, rcode, "POSITION_MIN3")
   Call set_optBidType(SASDGetValue(gSaSc, rcode, "BID_TYPE"))
   sUsrCreate = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   sUsrCreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   sUsrUpdate = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   sUsrUpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   txtCreate_User.Text = sUsrCreate
   txtCreate_DateTime.Text = ThaiDate(sUsrCreateDate)
   txtUpdate_User.Text = sUsrUpdate
   txtUpdate_DateTime.Text = ThaiDate(sUsrUpdateDate)
   out_ANN_SUBJECT = SASDGetValue(gSaSc, rcode, "ANN_SUBJECT")
   txtAnnSubject.Text = out_ANN_SUBJECT
   out_ANN_WISH = SASDGetValue(gSaSc, rcode, "ANN_WISH")
   txtAnnWish.Text = out_ANN_WISH
   out_ANN_ERN_AMT = Format_Number(Trim$(SASDGetValue(gSaSc, rcode, "ANN_ERN_AMT")), 2, False)
   txtAnnErnAmt.Text = out_ANN_ERN_AMT
   out_ANN_SHOW_PLACE = SASDGetValue(gSaSc, rcode, "ANN_SHOW_PLACE")
   txtAnnShowPlace.Text = out_ANN_SHOW_PLACE
   out_ANN_SHOW_PLACE_BY = SASDGetValue(gSaSc, rcode, "ANN_SHOW_PLACE_BY")
   txtAnnShowPlaceby.Text = out_ANN_SHOW_PLACE_BY
   out_ANN_AUCTION_PLACE = SASDGetValue(gSaSc, rcode, "ANN_AUCTION_PLACE")
   txtAnnAuctionPlace.Text = out_ANN_AUCTION_PLACE
   out_ANN_AUCTION_DATETIME = SASDGetValue(gSaSc, rcode, "ANN_AUCTION_DATETIME")
   sMskDate = out_ANN_AUCTION_DATETIME
   If sMskDate <> "" Then
      MskDate(1).Text = ThaiDate(sMskDate, True)
      sMskDate = Trim$(Mid$(sMskDate, 12, 5))
      If sMskDate <> "" Then
         If Trim$(Mid$(sMskDate, 3, 1)) = ":" Then
            mskAuctionTime.Text = sMskDate
         End If
      End If
   Else
      MskDate(1).Text = gConstMskDate
      out_ANN_AUCTION_DATETIME = ""
   End If
   out_ANN_SIGN_NAME = SASDGetValue(gSaSc, rcode, "ANN_SIGN_NAME")
   cboDocName1.Text = out_ANN_SIGN_NAME
   MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   'txtTel.Text = gUser.Org_Tel
   txtDescAdderss.Text = gUser.Org_FullName
   out_ANN_SIGN_POS = SASDGetValue(gSaSc, rcode, "ANN_SIGN_POS")
   txtPostionDonName1.Text = out_ANN_SIGN_POS
   out_ANN_REMARK = SASDGetValue(gSaSc, rcode, "ANN_REMARK")
   txtAnnRemark.Text = out_ANN_REMARK
   out_NOTE_ORG_PART = SASDGetValue(gSaSc, rcode, "NOTE_ORG_PART")
   txtSubGov.Text = out_NOTE_ORG_PART
   out_NOTE_SUBJECT = SASDGetValue(gSaSc, rcode, "NOTE_SUBJECT")
   txtSubject.Text = out_NOTE_SUBJECT
   out_NOTE_INFORM = SASDGetValue(gSaSc, rcode, "NOTE_INFORM")
   txtInform.Text = out_NOTE_INFORM
   out_NOTE_APPR_DESC = SASDGetValue(gSaSc, rcode, "NOTE_APPR_DESC")
   txtFollowApporve.Text = out_NOTE_APPR_DESC
   sMskDate = SASDGetValue(gSaSc, rcode, "NOTE_APPR_DATE")
   If sMskDate <> "" Then
      out_NOTE_APPR_DATE = ThaiDate(sMskDate, True)
      MskDate(4).Text = out_NOTE_APPR_DATE
   Else
      MskDate(4).Text = gConstMskDate
      out_NOTE_APPR_DATE = ""
   End If
   out_NOTE_APPR_PROC_DESC = SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_DESC")
   txtApprove.Text = out_NOTE_APPR_PROC_DESC
   out_NOTE_APPR_PROC_AMT = Format_Number(Trim$(SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_AMT")), 0, False)
   txtAppAmountDetail.Text = out_NOTE_APPR_PROC_AMT
   out_NOTE_COST_AMT = Format_Number(Trim$(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")), 2, False)
   txtComEstimateAmt.Text = out_NOTE_COST_AMT
   out_NOTE_BIDDER_NAME = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_NAME")
   txtResualt.Text = out_NOTE_BIDDER_NAME
   out_NOTE_BIDDER_NO = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_NO")
   txtAddNo.Text = out_NOTE_BIDDER_NO
   out_NOTE_BIDDER_MOO = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_MOO")
   txtMoo.Text = out_NOTE_BIDDER_MOO
   out_NOTE_BIDDER_ROAD = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_ROAD")
   txtRoad.Text = out_NOTE_BIDDER_ROAD
   out_NOTE_BIDDER_TUMBON = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_TUMBON")
   txtTumbon.Text = out_NOTE_BIDDER_TUMBON
   out_NOTE_BIDDER_AMPHUR = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_AMPHUR")
   txtDistinct.Text = out_NOTE_BIDDER_AMPHUR
   out_NOTE_BIDDER_PROVINCE = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PROVINCE")
   cboConPrv.Text = out_NOTE_BIDDER_PROVINCE
   out_NOTE_BIDDER_PRICE = Format_Number(Trim$(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")), 2, False)
   txtSendPrice.Text = out_NOTE_BIDDER_PRICE
   out_NOTE_SIGN_NAME = SASDGetValue(gSaSc, rcode, "NOTE_SIGN_NAME")
   cboSignName.Text = out_NOTE_SIGN_NAME
   out_NOTE_SIGN_POS = SASDGetValue(gSaSc, rcode, "NOTE_SIGN_POS")
   txtSignPos.Text = out_NOTE_SIGN_POS
   
   lblDocStatus.Caption = "สถานะ - " & DecodeDocStatus(SASDGetValue(gSaSc, rcode, "DOC_STATUS"))
   
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(CONST_COL_COUNT - 1) As String
mCanEDIT = "Y"
   For i = 0 To Rowcount - 1
      pData(CONST_NO) = i + 1
      pData(CONST_PART_DISPOSAL_D_ID) = SASDGetValue_Array(gSaSc, rcode, "PART_DISPOSAL_D_ID", i)
      pData(CONST_PART_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, rcode, "PART_DISPOSAL_ID", i)
      pData(CONST_JN5_D_ID) = SASDGetValue_Array(gSaSc, rcode, "JN5_D_ID", i)
      pData(CONST_DOC_NO) = SASDGetValue_Array(gSaSc, rcode, "DOC_NO", i)
      pData(CONST_JN5DOC_DATE) = SASDGetValue_Array(gSaSc, rcode, "JN5DOC_DATE", i)
      
      If pData(CONST_JN5DOC_DATE) <> "" Then
         pData(CONST_JN5DOC_DATE) = ThaiDate(pData(CONST_JN5DOC_DATE))
      End If
      If Trim(SASDGetValue_Array(gSaSc, rcode, "PART_P126_ID", i)) <> "" Then
         mCanEDIT = "N"
      End If
      pData(CONST_MAKE_ID) = SASDGetValue_Array(gSaSc, rcode, "MAKE_ID", i)
      pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSaSc, rcode, "MAKE_CODE", i)
      pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSaSc, rcode, "MAKE_NAME", i)
      pData(CONST_PART_CODE) = SASDGetValue_Array(gSaSc, rcode, "PART_CODE", i)
      pData(CONST_PART_NAME) = SASDGetValue_Array(gSaSc, rcode, "PART_NAME", i)
      pData(CONST_QUANTITY) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "QUANTITY", i), 0, True)
      pData(CONST_CURRENT_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "CURRENT_PRICE", i), 2, True)
      pData(CONST_LAST_SALES_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "LAST_SALES_PRICE", i), 2, True)
      pData(CONST_PRICE_MIN) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE_MIN", i), 2, True)
      pData(CONST_PRICE_SALES) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE_SALES", i), 2, True)
      pData(CONST_CANCEL_ANN_REASON) = SASDGetValue_Array(gSaSc, rcode, "CANCEL_ANN_REASON", i)
         pData(CONST_CANCEL_ANN_FLAG) = SASDGetValue_Array(gSaSc, rcode, "CANCEL_ANN_FLAG", i)
         If pData(CONST_CANCEL_ANN_FLAG) = CONST_Y Then
            pData(CONST_STATUS) = CONST_Y_DETAIL
         Else
            pData(CONST_STATUS) = CONST_N_DETAIL
         End If
      mCArray.Add pData
   Next
   mCGridEx.Rebind
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case "O"
         DecodeDocStatus = "สร้างประกาศ"
      Case "W"
         DecodeDocStatus = "ยกเลิกประกาศ"
      Case "C"
         DecodeDocStatus = "จบการประมูลชำระเงินแล้ว"
      Case "D"
         DecodeDocStatus = "จบการประมูล(ผู้ซื้อไม่มารับของ)"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Sub set_optBidType(ByVal bidType As String)
   Select Case bidType
      Case "1"
         optBidType(0).value = True
      Case "2"
         optBidType(1).value = True
      Case Else
         Call clear_optBidType
   End Select
End Sub

Private Sub clear_optBidType()
   optBidType(0).value = False
   optBidType(1).value = False
End Sub

Private Sub Check_DocStatus(ByVal sDocStatus As String)
   On Error GoTo ErrHandle
   If sDocStatus = PART_DISPOSAL_STATUS_CLOSE Or sDocStatus = "D" Then ' ปิด
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      Call GetResMsg(0, "เอกสารนี้ไม่อยู่ในสถานะแก้ไขข้อมูลได้", , vbInformation, MSG_TITLE_INFORMATION)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_DocStatus")
   Err.Raise gErrhandler.LastErrNo, "Check_DocStatus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee_min1_Change()
   txtPosition_1.Text = cboCommittee_min1.Text2
End Sub

Private Sub cboCommittee_min1_Click()
   txtPosition_1.Text = cboCommittee_min1.Text2
End Sub

Private Sub cboCommittee_min2_Change()
   txtPosition_2.Text = cboCommittee_min2.Text2
End Sub

Private Sub cboCommittee_min2_Click()
   txtPosition_2.Text = cboCommittee_min2.Text2
End Sub

Private Sub cboCommittee_min3_Change()
   txtPosition_3.Text = cboCommittee_min3.Text2
End Sub

Private Sub cboCommittee_min3_Click()
   txtPosition_3.Text = cboCommittee_min3.Text2
End Sub


' ADDed 01/06/2554

Private Sub cboCommittee_Sale1_Change()
   txtPositionSale1.Text = cboCommittee_Sale1.Text2
End Sub
Private Sub cboCommittee_Sale1_Click()
   txtPositionSale1.Text = cboCommittee_Sale1.Text2
End Sub
Private Sub cboCommittee_Sale2_Change()
   txtPositionSale2.Text = cboCommittee_Sale2.Text2
End Sub
Private Sub cboCommittee_Sale2_Click()
   txtPositionSale2.Text = cboCommittee_Sale2.Text2
End Sub
Private Sub cboCommittee_Sale3_Change()
   txtPositionSale3.Text = cboCommittee_Sale3.Text2
End Sub
Private Sub cboCommittee_Sale3_Click()
   txtPositionSale3.Text = cboCommittee_Sale3.Text2
End Sub

' END Added

Private Sub cboDocName1_Change()
   txtPostionDonName1.Text = cboDocName1.Text2
End Sub

Private Sub cboDocName1_Click()
   txtPostionDonName1.Text = cboDocName1.Text2
End Sub

Private Sub cboSignName_Change()
   txtSignPos.Text = cboSignName.Text2
End Sub

Private Sub cboSignName_Click()
   txtSignPos.Text = cboSignName.Text2
End Sub

Public Sub PRINT_Tab_Control_TABDETAIL()
   On Error GoTo ErrHandle
   Dim pcon As Collection
   Dim pHwnd As Collection
   Dim i As Long
   If Not gConColl Is Nothing And Not gConHwnd Is Nothing Then
      Set pcon = New Collection
      Set pHwnd = New Collection
         If (TypeOf stbDetail Is SmartTab) Then
               stbDetail.DrawImage
               For i = 1 To stbDetail.MenuCount
                  If Not CheckHaveHwnd(stbDetail.hwnd(i - 1)) Then
                     Call pcon.Add(stbDetail)
                     Call pHwnd.Add(stbDetail.hwnd(i - 1))
                  End If
               Next
               Call gConColl.Add(pcon)
               Call gConHwnd.Add(pHwnd)
         End If
      '==========================================
  End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Refresh_Tab_Control")
    Err.Raise gErrhandler.LastErrNo, "Refresh_Tab_Control", gErrhandler.LastErrMsg
End Sub

Public Sub PRINT_Tab_Control_TABDEAL()
   On Error GoTo ErrHandle
   Dim pcon As Collection
   Dim pHwnd As Collection
'   Dim ctl As control
   Dim i As Long
   If Not gConColl Is Nothing And Not gConHwnd Is Nothing Then
      Set pcon = New Collection
      Set pHwnd = New Collection
         If (TypeOf stbDeal Is SmartTab) Then
               stbDeal.DrawImage
               For i = 1 To stbDeal.MenuCount
                  If Not CheckHaveHwnd(stbDeal.hwnd(i - 1)) Then
                     Call pcon.Add(stbDeal)
                     Call pHwnd.Add(stbDeal.hwnd(i - 1))
                  End If
               Next
               Call gConColl.Add(pcon)
               Call gConHwnd.Add(pHwnd)
         End If
      '==========================================
  End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Refresh_Tab_Control")
    Err.Raise gErrhandler.LastErrNo, "Refresh_Tab_Control", gErrhandler.LastErrMsg
End Sub

Private Function CheckHaveHwnd(pHwnd As Long) As Boolean
   Dim i As Long
   Dim j As Long
   Dim tmpColl As Collection
   CheckHaveHwnd = False
   For i = 1 To gConHwnd.count
      Set tmpColl = gConHwnd.Item(i)
      For j = 1 To tmpColl.count
         If tmpColl.Item(j) = pHwnd Then
            CheckHaveHwnd = True
            Exit Function
         End If
      Next j
      Set tmpColl = Nothing
   Next i
End Function

Private Sub ReplaceData()
   Dim sMskDate As String
   If mScreenMasterMode.Mode <> Add Then
      txtAnnSubject.Text = out_ANN_SUBJECT
      txtAnnWish.Text = out_ANN_WISH
      txtAnnErnAmt.Text = out_ANN_ERN_AMT
      txtAnnShowPlace.Text = out_ANN_SHOW_PLACE
      txtAnnShowPlaceby.Text = out_ANN_SHOW_PLACE_BY
      txtAnnAuctionPlace.Text = out_ANN_AUCTION_PLACE
      sMskDate = Trim(out_ANN_AUCTION_DATETIME)
      If sMskDate <> "" Then
         MskDate(1).Text = ThaiDate(sMskDate, True)
         sMskDate = Trim$(Mid$(sMskDate, 12, 5))
         If sMskDate <> "" Then
            If Trim$(Mid$(sMskDate, 3, 1)) = ":" Then
               mskAuctionTime.Text = sMskDate
            End If
         End If
      Else
         MskDate(1).Text = gConstMskDate
         out_ANN_AUCTION_DATETIME = ""
      End If
      cboDocName1.Text = out_ANN_SIGN_NAME
      MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      'txtTel.Text = gUser.Org_Tel
      txtDescAdderss.Text = gUser.Org_FullName
      txtPostionDonName1.Text = out_ANN_SIGN_POS
      txtAnnRemark.Text = out_ANN_REMARK
      txtSubGov.Text = out_NOTE_ORG_PART
      txtSubject.Text = out_NOTE_SUBJECT
      txtInform.Text = out_NOTE_INFORM
      txtFollowApporve.Text = out_NOTE_APPR_DESC
      sMskDate = Trim(out_NOTE_APPR_DATE)
      If sMskDate <> "" Then
         out_NOTE_APPR_DATE = sMskDate
         MskDate(4).Text = out_NOTE_APPR_DATE
      Else
         MskDate(4).Text = gConstMskDate
         out_NOTE_APPR_DATE = ""
      End If
      txtApprove.Text = out_NOTE_APPR_PROC_DESC
      txtAppAmountDetail.Text = out_NOTE_APPR_PROC_AMT
      txtComEstimateAmt.Text = out_NOTE_COST_AMT
      txtResualt.Text = out_NOTE_BIDDER_NAME
      txtAddNo.Text = out_NOTE_BIDDER_NO
      txtMoo.Text = out_NOTE_BIDDER_MOO
      txtRoad.Text = out_NOTE_BIDDER_ROAD
      txtTumbon.Text = out_NOTE_BIDDER_TUMBON
      txtDistinct.Text = out_NOTE_BIDDER_AMPHUR
      cboConPrv.Text = out_NOTE_BIDDER_PROVINCE
      txtSendPrice.Text = out_NOTE_BIDDER_PRICE
      cboSignName.Text = out_NOTE_SIGN_NAME
      txtSignPos.Text = out_NOTE_SIGN_POS
   End If
End Sub

Private Sub FillTotalPriceSale(Optional ByVal blnClearData As Boolean = False)
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim totPrice As Double

   If blnClearData Then
      txtTotPriceSale.Text = ""
   Else
      totPrice = 0
      If Not mCArray Is Nothing Then
         If mCArray.ItemCount > 0 Then
            For i = 1 To mCArray.ItemCount
               totPrice = totPrice + modUtil.ToDbl(mCArray.data(i, CONST_PRICE_SALES))
            Next i
            
            txtTotPriceSale.Text = modUtil.Format_Number(CStr(totPrice), 2, True)
         Else
            txtTotPriceSale.Text = ""
         End If
      Else
         txtTotPriceSale.Text = ""
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillTotalPriceSale")
   Err.Raise gErrhandler.LastErrNo, "FillTotalPriceSale", gErrhandler.LastErrMsg
End Sub

Private Function CheckCommitteeMinSaleDup(Optional ByRef retMsg As String = "") As Boolean
On Error GoTo ErrHandle

   Dim blnDup As Boolean
   Dim strMsg As String
   
   blnDup = False
   strMsg = ""
   If (Trim$(cboCommittee_min1.Text) <> "" And Trim$(cboCommittee_min2.Text) <> "" And Trim$(cboCommittee_min3.Text) <> "" _
   And Trim$(cboCommittee_Sale1.Text) <> "" And Trim$(cboCommittee_Sale2.Text) <> "" And Trim$(cboCommittee_Sale3.Text) <> "") Then
      If ((Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_Sale1.Text) _
            Or Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_Sale2.Text) _
            Or Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_Sale3.Text)) _
         And (Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_Sale1.Text) _
            Or Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_Sale2.Text) _
            Or Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_Sale3.Text)) _
         And (Trim$(cboCommittee_min3.Text) = Trim$(cboCommittee_Sale1.Text) _
            Or Trim$(cboCommittee_min3.Text) = Trim$(cboCommittee_Sale2.Text) _
            Or Trim$(cboCommittee_min3.Text) = Trim$(cboCommittee_Sale3.Text))) Then
         blnDup = True
         strMsg = "ข้อมูลไม่ถูกต้อง ชื่อกรรมการประเมินราคาขั้นต่ำและชื่อกรรมการขายทอดตลาด ซ้ำกันทั้งหมดไม่ได้"
      Else
         strMsg = ""
      End If
   Else
      strMsg = "ข้อมูลที่นำมาตรวจสอบไม่ถูกต้อง"
   End If
   
   retMsg = strMsg
   CheckCommitteeMinSaleDup = blnDup
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckCommitteeMinSaleDup")
   Err.Raise gErrhandler.LastErrNo, "CheckCommitteeMinSaleDup", gErrhandler.LastErrMsg
End Function


