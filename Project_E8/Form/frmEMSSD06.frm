VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSSD06 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7530
   ClientLeft      =   135
   ClientTop       =   1845
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7530
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   90
      TabIndex        =   91
      Top             =   -45
      Width           =   11580
      Begin VB.Frame fraTab3_Gov 
         BackColor       =   &H00F6CB8E&
         Height          =   4665
         Left            =   60
         TabIndex        =   147
         Top             =   1470
         Visible         =   0   'False
         Width           =   11415
         Begin VB.CommandButton cmdPrintNote 
            Caption         =   "พิมพ์บันทึกข้อตกลง"
            Height          =   345
            Left            =   9600
            TabIndex        =   63
            Top             =   4230
            Width           =   1710
         End
         Begin VB.Frame Frame6 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ผู้ซื้อ"
            Height          =   1335
            Left            =   90
            TabIndex        =   148
            Top             =   2060
            Width           =   11235
            Begin VB.ComboBox cboNoteBidderProvince 
               Height          =   315
               Left            =   9165
               Style           =   2  'Dropdown List
               TabIndex        =   59
               Top             =   540
               Width           =   1905
            End
            Begin EMS.SmartTextBox txtNoteBidderName 
               Height          =   315
               Left            =   1425
               TabIndex        =   53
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
            Begin EMS.SmartTextBox txtNoteBidderNo 
               Height          =   315
               Left            =   5445
               TabIndex        =   54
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
            Begin EMS.SmartTextBox txtNoteBidderMoo 
               Height          =   315
               Left            =   7830
               TabIndex        =   55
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
            Begin EMS.SmartTextBox txtNoteBidderRoad 
               Height          =   315
               Left            =   9165
               TabIndex        =   56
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
            Begin EMS.SmartTextBox txtNoteBidderTumbon 
               Height          =   315
               Left            =   1425
               TabIndex        =   57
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
            Begin EMS.SmartTextBox txtNoteBidderAmphur 
               Height          =   315
               Left            =   5445
               TabIndex        =   58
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
            Begin EMS.SmartTextBox txtNoteBidderPrice 
               Height          =   315
               Left            =   1425
               TabIndex        =   60
               Top             =   900
               Width           =   1695
               _ExtentX        =   2990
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
            Begin VB.Label Label63 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปรากฏว่า"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   690
               TabIndex        =   157
               Top             =   240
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
               TabIndex        =   156
               Top             =   600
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
               TabIndex        =   155
               Top             =   600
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
               TabIndex        =   154
               Top             =   600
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
               TabIndex        =   153
               Top             =   240
               Width           =   345
            End
            Begin VB.Label Label51 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หมู่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7560
               TabIndex        =   152
               Top             =   240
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
               TabIndex        =   151
               Top             =   240
               Width           =   660
            End
            Begin VB.Label Label64 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3240
               TabIndex        =   150
               Top             =   960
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
               TabIndex        =   149
               Top             =   960
               Width           =   1125
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   10680
            Picture         =   "frmEMSSD06.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   1320
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   3660
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin EMS.SmartTextBox txtNoteCostAmt 
            Height          =   315
            Left            =   9120
            TabIndex        =   52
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
            TabIndex        =   40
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
         Begin EMS.SmartTextBox txtNoteApprDesc 
            Height          =   315
            Left            =   1500
            TabIndex        =   47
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
         Begin EMS.SmartTextBox txtNoteApprProcAmt 
            Height          =   315
            Left            =   5370
            TabIndex        =   51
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
         Begin EMS.SmartTextBox txtTelNumber 
            Height          =   315
            Left            =   8535
            TabIndex        =   44
            Top             =   240
            Width           =   1395
            _ExtentX        =   2461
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
         Begin EMS.SmartTextBox txtNoteSubject 
            Height          =   315
            Left            =   1500
            TabIndex        =   45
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
         Begin EMS.SmartTextBox txtNoteInform 
            Height          =   315
            Left            =   1500
            TabIndex        =   46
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
         Begin EMS.SmartTextBox txtNoteSignPos 
            Height          =   315
            Left            =   6915
            TabIndex        =   62
            Top             =   3880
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   9360
            TabIndex        =   48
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
         Begin EMS.SmartTextBox txtNoteApprProcDesc 
            Height          =   315
            Left            =   1515
            TabIndex        =   50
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
         Begin EMS.ComboSelect cboNoteSignName 
            Height          =   315
            Left            =   6915
            TabIndex        =   61
            Top             =   3520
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   4065
            TabIndex        =   43
            Top             =   240
            Width           =   3960
            _ExtentX        =   6985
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   2940
            TabIndex        =   41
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
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4770
            TabIndex        =   170
            Top             =   1740
            Width           =   555
         End
         Begin VB.Label Label54 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตามอนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   169
            Top             =   1380
            Width           =   705
         End
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ส่วนราชการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   585
            TabIndex        =   168
            Top             =   285
            Width           =   840
         End
         Begin VB.Label Label55 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "โทร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8070
            TabIndex        =   167
            Top             =   285
            Width           =   375
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เรื่อง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1095
            TabIndex        =   166
            Top             =   645
            Width           =   330
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เรียน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1035
            TabIndex        =   165
            Top             =   1005
            Width           =   390
         End
         Begin VB.Label Label46 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6495
            TabIndex        =   164
            Top             =   3580
            Width           =   360
         End
         Begin VB.Label Label45 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6225
            TabIndex        =   163
            Top             =   3940
            Width           =   630
         End
         Begin VB.Label Label42 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   8820
            TabIndex        =   162
            Top             =   1380
            Width           =   480
         End
         Begin VB.Label Label43 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อนุมัติดำเนินการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   161
            Top             =   1740
            Width           =   1185
         End
         Begin VB.Label Label44 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6120
            TabIndex        =   160
            Top             =   1740
            Width           =   555
         End
         Begin VB.Label Label61 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "คณะกรรมการฯ ประเมินเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6720
            TabIndex        =   159
            Top             =   1740
            Width           =   2325
         End
         Begin VB.Label Label62 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10710
            TabIndex        =   158
            Top             =   1710
            Width           =   345
         End
      End
      Begin VB.Frame fra_User 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   405
         Left            =   60
         TabIndex        =   103
         Top             =   6180
         Width           =   11415
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3750
            TabIndex        =   78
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
            Left            =   9465
            TabIndex        =   80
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   870
            TabIndex        =   77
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
            Left            =   6495
            TabIndex        =   79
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
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8670
            TabIndex        =   107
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
            TabIndex        =   106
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
            TabIndex        =   105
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
            TabIndex        =   104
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
         TabIndex        =   94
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
            Top             =   165
            Width           =   885
         End
         Begin VB.OptionButton optBidType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตกลงราคา"
            Height          =   255
            Index           =   1
            Left            =   3210
            TabIndex        =   2
            Top             =   165
            Width           =   1065
         End
         Begin EMS.SmartTextBox txtBudgerYear 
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
            Left            =   6910
            Picture         =   "frmEMSSD06.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   135
            Width           =   335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   11020
            TabIndex        =   6
            Top             =   135
            Width           =   335
         End
         Begin EMS.SmartTextBox txtDocNo 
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   5790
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
         Begin EMS.SmartTextBox txtCancelAllReason 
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
            TabIndex        =   138
            Top             =   555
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
            TabIndex        =   108
            Top             =   195
            Width           =   1350
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ประกาศ "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   8040
            TabIndex        =   102
            Top             =   195
            Width           =   975
         End
         Begin VB.Label lblStampDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปิดประกาศ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4600
            TabIndex        =   101
            Top             =   195
            Width           =   1140
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   92
         Top             =   6210
         Width           =   11310
      End
      Begin EMS_Control.SmartTab stbAuction 
         Height          =   375
         Left            =   60
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1110
         Width           =   7845
         _ExtentX        =   13838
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
      Begin EMS_Control.SmartTab stbDeal 
         Height          =   495
         Left            =   60
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1110
         Width           =   7785
         _ExtentX        =   13732
         _ExtentY        =   873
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
      Begin VB.Frame fraTab1_Grid 
         BackColor       =   &H00F6CB8E&
         Height          =   4665
         Left            =   60
         TabIndex        =   95
         Top             =   1500
         Width           =   11415
         Begin VB.CheckBox chkCancelAnnFlagD 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ยกเลิก"
            Height          =   195
            Left            =   330
            TabIndex        =   23
            Top             =   4335
            Width           =   780
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   10230
            TabIndex        =   25
            Top             =   2850
            Width           =   1095
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2325
            Left            =   90
            TabIndex        =   11
            Top             =   120
            Width           =   11235
            _ExtentX        =   19817
            _ExtentY        =   4101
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
            FormatStyle(1)  =   "frmEMSSD06.frx":0E00
            FormatStyle(2)  =   "frmEMSSD06.frx":0F5C
            FormatStyle(3)  =   "frmEMSSD06.frx":100C
            FormatStyle(4)  =   "frmEMSSD06.frx":10C0
            FormatStyle(5)  =   "frmEMSSD06.frx":1198
            FormatStyle(6)  =   "frmEMSSD06.frx":1250
            ImageCount      =   0
            PrinterProperties=   "frmEMSSD06.frx":1330
         End
         Begin EMS.SmartTextBox txtOffEq_TypeCode 
            Height          =   315
            Left            =   1500
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   2490
            Width           =   825
            _ExtentX        =   1455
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
         Begin EMS.SmartTextBox txtCurrent_Price 
            Height          =   315
            Left            =   2340
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   3570
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtLast_Sale_Price 
            Height          =   315
            Left            =   8820
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   3210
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
            Top             =   3570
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
         Begin EMS.SmartTextBox txtOffEq_TypeName 
            Height          =   315
            Left            =   2340
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   2490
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
         Begin EMS.SmartTextBox txtPrice_Sale 
            Height          =   315
            Left            =   8820
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   3570
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   8820
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   2850
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOffEq_Name 
            Height          =   315
            Left            =   2340
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   2850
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
         Begin EMS.SmartTextBox txtOffEq_Code 
            Height          =   315
            Left            =   1500
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   2850
            Width           =   825
            _ExtentX        =   1455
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
         Begin EMS.SmartTextBox txtCancelAnnReason 
            Height          =   315
            Left            =   2340
            TabIndex        =   24
            Top             =   4290
            Width           =   7830
            _ExtentX        =   13811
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
            TabStop         =   0   'False
            Top             =   2490
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10230
            TabIndex        =   26
            Top             =   3210
            Width           =   1095
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   10230
            TabIndex        =   27
            Top             =   3570
            Width           =   1095
         End
         Begin EMS.SmartTextBox txtOffEqNo 
            Height          =   315
            Left            =   1500
            TabIndex        =   90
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2340
            TabIndex        =   22
            Top             =   3930
            Width           =   7815
            _ExtentX        =   13785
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
         Begin VB.Label Label39 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1620
            TabIndex        =   172
            Top             =   3975
            Width           =   675
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   195
            TabIndex        =   171
            Top             =   3255
            Width           =   1200
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   285
            TabIndex        =   146
            Top             =   2535
            Width           =   1110
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาขายทอดตลาด (รวม)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7035
            TabIndex        =   144
            Top             =   2520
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
            TabIndex        =   137
            Top             =   4335
            Width           =   1065
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   840
            TabIndex        =   110
            Top             =   2895
            Width           =   555
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8265
            TabIndex        =   109
            Top             =   2880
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
            TabIndex        =   100
            Top             =   3255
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
            TabIndex        =   99
            Top             =   3615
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
            TabIndex        =   98
            Top             =   3645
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
            TabIndex        =   97
            Top             =   3615
            Width           =   1335
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1485
            TabIndex        =   96
            Top             =   3600
            Width           =   45
         End
      End
      Begin VB.Frame fraTab4_Doc 
         BackColor       =   &H00F6CB8E&
         Height          =   4665
         Left            =   60
         TabIndex        =   123
         Top             =   1500
         Visible         =   0   'False
         Width           =   11415
         Begin VB.CommandButton cmdPrintPayout 
            Caption         =   "พิมพ์ประกาศขายทอดตลาด"
            Height          =   345
            Left            =   8970
            TabIndex        =   76
            Top             =   4200
            Width           =   2250
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00F6CB8E&
            Height          =   3180
            Left            =   6780
            TabIndex        =   124
            Top             =   270
            Width           =   4530
            Begin EMS.SmartTextBox txtAnnPosition 
               Height          =   315
               Left            =   960
               TabIndex        =   74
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
            Begin EMS.SmartTextBox txtAnnRemark 
               Height          =   1260
               Left            =   960
               TabIndex        =   75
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
            Begin EMS.ComboSelect cboAnnSignName 
               Height          =   315
               Left            =   960
               TabIndex        =   73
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
               TabIndex        =   127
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
               TabIndex        =   126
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
               TabIndex        =   125
               Top             =   615
               Width           =   195
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   4230
            Picture         =   "frmEMSSD06.frx":1508
            Style           =   1  'Graphical
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   2385
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskAuctionTime 
            Height          =   330
            Left            =   2940
            TabIndex        =   72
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
            Left            =   1860
            TabIndex        =   64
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
         Begin EMS.SmartTextBox txtAnnWish 
            Height          =   315
            Left            =   2940
            TabIndex        =   65
            Top             =   810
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
         Begin EMS.SmartTextBox txtAnnErnAmt 
            Height          =   315
            Left            =   2940
            TabIndex        =   66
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
            TabIndex        =   67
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
         Begin EMS.SmartTextBox txtAnnShowPlaceby 
            Height          =   315
            Left            =   2940
            TabIndex        =   68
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
            Height          =   315
            Index           =   1
            Left            =   2940
            TabIndex        =   69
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
            TabIndex        =   71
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
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "น. เป็นต้นไป"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3495
            TabIndex        =   136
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
            TabIndex        =   135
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
            TabIndex        =   134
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
            TabIndex        =   133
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
            TabIndex        =   132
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
            TabIndex        =   131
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
            TabIndex        =   130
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
            TabIndex        =   129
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
            TabIndex        =   128
            Top             =   465
            Width           =   405
         End
      End
      Begin VB.Frame fraTab2_Commit 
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
         TabIndex        =   111
         Top             =   1470
         Width           =   11415
         Begin VB.Frame Frame5 
            BackColor       =   &H00F6CB8E&
            Caption         =   "กรรมการประเมินราคาขั้นต่ำ"
            Height          =   1755
            Left            =   240
            TabIndex        =   115
            Top             =   360
            Width           =   11040
            Begin EMS.ComboSelect cboCommittee 
               Height          =   315
               Index           =   0
               Left            =   2985
               TabIndex        =   28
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
            Begin EMS.SmartTextBox txtCommitteePos 
               Height          =   315
               Index           =   0
               Left            =   8310
               TabIndex        =   29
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
            Begin EMS.ComboSelect cboCommittee 
               Height          =   315
               Index           =   1
               Left            =   2985
               TabIndex        =   30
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
            Begin EMS.SmartTextBox txtCommitteePos 
               Height          =   315
               Index           =   1
               Left            =   8310
               TabIndex        =   31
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
            Begin EMS.ComboSelect cboCommittee 
               Height          =   315
               Index           =   2
               Left            =   2985
               TabIndex        =   32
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
            Begin EMS.SmartTextBox txtCommitteePos 
               Height          =   315
               Index           =   2
               Left            =   8310
               TabIndex        =   33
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
               TabIndex        =   122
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
               TabIndex        =   121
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
               TabIndex        =   120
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
               TabIndex        =   119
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
               TabIndex        =   118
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
               TabIndex        =   117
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
               TabIndex        =   116
               Top             =   1260
               Width           =   2565
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00F6CB8E&
            Caption         =   "กรรมการขายทอดตลาด"
            Height          =   1890
            Left            =   240
            TabIndex        =   112
            Top             =   2310
            Width           =   11040
            Begin EMS.ComboSelect cboCommittee 
               Height          =   315
               Index           =   3
               Left            =   2985
               TabIndex        =   34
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
            Begin EMS.ComboSelect cboCommittee 
               Height          =   315
               Index           =   5
               Left            =   2985
               TabIndex        =   38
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
            Begin EMS.SmartTextBox txtCommitteePos 
               Height          =   315
               Index           =   3
               Left            =   8310
               TabIndex        =   35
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
            Begin EMS.SmartTextBox txtCommitteePos 
               Height          =   315
               Index           =   5
               Left            =   8310
               TabIndex        =   39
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
            Begin EMS.ComboSelect cboCommittee 
               Height          =   315
               Index           =   4
               Left            =   2985
               TabIndex        =   36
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
            Begin EMS.SmartTextBox txtCommitteePos 
               Height          =   315
               Index           =   4
               Left            =   8310
               TabIndex        =   37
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
               TabIndex        =   143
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
               TabIndex        =   142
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
               TabIndex        =   141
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
               TabIndex        =   140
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
               TabIndex        =   139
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
               TabIndex        =   114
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
               TabIndex        =   113
               Top             =   375
               Width           =   2520
            End
         End
      End
      Begin VB.Label lblDocStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8160
         TabIndex        =   145
         Top             =   1140
         Width           =   555
      End
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   90
      TabIndex        =   93
      Top             =   6660
      Width           =   11580
      Begin VB.CommandButton cmdPrintMin 
         Caption         =   "พิมพ์บัญชีประเมินราคาขั้นต่ำ"
         Height          =   375
         Left            =   5220
         TabIndex        =   85
         Top             =   45
         Width           =   2145
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   60
         TabIndex        =   81
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์ใบแนบ"
         Height          =   375
         Left            =   7440
         TabIndex        =   86
         Top             =   45
         Width           =   1110
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1290
         TabIndex        =   82
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2520
         TabIndex        =   83
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8760
         TabIndex        =   87
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3750
         TabIndex        =   84
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10140
         TabIndex        =   89
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10140
         TabIndex        =   88
         Top             =   45
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSSD06"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD06"
Private Const SCREEN_ID = "EMSSD06"
Private Const TITLE_NAME = "ประกาศขายทอดตลาด"

Private Const CONST_Y As String = "Y"
Private Const CONST_N As String = "N"

Private Const CONST_DRAFT As String = "O"
Private Const CONST_CANCELED As String = "W"
Private Const CONST_DONE As String = "C"
Private Const CONST_DENY As String = "D"

Private Const CONST_ROLE_CODE_MIN As String = "MIN"
Private Const CONST_ROLE_CODE_SALES As String = "SALES"

Private Const CONST_COMMITTEE_1_ROLE = "ประธานคณะกรรมการ"
Private Const CONST_COMMITTEE_ROLE = "กรรมการ"

Private Const CONST_Y_DETAIL As String = "ยกเลิกขายทอดตลาด"
Private Const CONST_N_DETAIL As String = "ขายทอดตลาด"

Private Const GET_OFF_EQ_PROCESS_OPT_D06 As String = "A"
Private Const CONST_DATE_DOC As Integer = 0
Private Const CONST_DATE_AUCTION As Integer = 1
Private Const CONST_DATE_NOTE_APPR As Integer = 2

Private Const CONST_OPT_TYPE_AUCTION = 0
Private Const CONST_OPT_TYPE_DEAL = 1

Private Const PROCESS_OPTION As String = "A"

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mOffEqDisID As String
Private mOffEqDislNo As String
Private mDisDocStatus As String
Private mDisDocOrgId As String
Private mBudgetType As String

Private mJN5_DocDate As String

Private mCboProvince() As String

'!!!! DO NOT REARRANGE THESE ORDER
'IT'S DEPENDING ON CONTROLS INDEX
Private Enum Committee
   M_1 = 0
   M_2
   M_3
   S_1
   S_2
   S_3
   CBO_COUNT
End Enum
'#################################

Private Enum GCOL
   C_ORDER_NO = 0
   
   C_JN5_DOC_NO
   
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   
   C_OFF_EQ_NO
   
   C_QUANTITY
   C_PRICE_MIN_DISP
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   C_PRICE_SALES
   
   C_CANCEL_ANN_FLAG_DISP
   C_CANCEL_ANN_REASON_D

   '-----------------
   C_PRICE_MIN
   C_CANCEL_ANN_FLAG_D
   
   'Hidden Data
   C_JN5_D_ID
   C_OFF_DISPOSAL_D_ID
   C_JN5_ID
   C_JN5_ORG_ID
   C_JN5_ORG_CODE
   C_JN5_ORG_SUBCODE
   C_JN5_ORG_NAME
   C_JN5_BUDGET_TYPE
   C_JN5_DOC_DATE
   C_JN5_BUDGET_YEAR
   C_JN5_FLAG_YEARLY
   C_OFF_P126_ID
   
   C_OFF_EQ_TYPE_ID
   C_OFF_EQ_TYPE_CODE
   
   C_ASSET_OFF_EQ_ID
   C_ASSET_OFF_EQ_CODE
   
   C_OFF_EQ_ID
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_OFF_EQ_SERIAL_NO
   
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE
   
   C_UNIT_PRICE
   C_REMARK
   C_FIX_PRICE_FLAG
   C_DENY_FLAG

   C_COUNT
End Enum

Public Event UnloadForm()

Private mObjectCode As String
Private mProductType As String

Public Property Let ObjectCode(pValue As String)
   mObjectCode = pValue
End Property

Public Property Let ProductType(pValue As String)
   mProductType = pValue
End Property

'------------------------------------------------------
' SERVICE CALLER
'------------------------------------------------------
Private Function LoadData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long, i As Long
   
   Dim sTemp As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim mServiceName As String
   
   Dim iComm As Integer
   Dim iCommOrder As Integer
   Dim sRoleCode As String
   
   LoadData = False
   
   mCArray.Clear
   
   mServiceName = "E13_GetOffDisposal"
   
   '---------------- In Case of First Query
   If mDisDocOrgId = "" Then
      mDisDocOrgId = gUser.ORG_ID
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXACTLY_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCESS_OPTION", GET_OFF_EQ_PROCESS_OPT_D06) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mDisDocOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If mOffEqDisID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", mOffEqDisID) Then GoTo BEFORE_EXIT
   ElseIf mOffEqDislNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mOffEqDislNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> OFF_DISPOSAL_ID && DOC_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   
   mOffEqDisID = SASDGetValue(gSaSc, lngSout, "OFF_DISPOSAL_ID")
   mOffEqDislNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mDisDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   mBudgetType = SASDGetValue(gSaSc, lngSout, "BUDGET_TYPE")

   mskOrgCode.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   txtTelNumber.Text = gUser.Parent_Org_Tel
   
   txtBudgerYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   MskDate(CONST_DATE_DOC).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"), , True)
   txtDocNo.Text = mOffEqDislNo
   
   Call DecodeBidType(SASDGetValue(gSaSc, lngSout, "BID_TYPE"))
   
   '-------------------------------------------------------------------------------------
   iCommOrder = 1
   For iComm = Committee.M_1 To Committee.M_3
      cboCommittee(iComm).Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE_" & CONST_ROLE_CODE_MIN & iCommOrder)
      txtCommitteePos(iComm).Text = SASDGetValue(gSaSc, lngSout, "POSITION_" & CONST_ROLE_CODE_MIN & iCommOrder)
      iCommOrder = iCommOrder + 1
   Next iComm
   iCommOrder = 1
   For iComm = Committee.S_1 To Committee.S_3
      cboCommittee(iComm).Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE_" & CONST_ROLE_CODE_SALES & iCommOrder)
      txtCommitteePos(iComm).Text = SASDGetValue(gSaSc, lngSout, "POSITION_" & CONST_ROLE_CODE_SALES & iCommOrder)
      iCommOrder = iCommOrder + 1
   Next iComm
   '-------------------------------------------------------------------------------------
   
   txtAnnSubject.Text = SASDGetValue(gSaSc, lngSout, "ANN_SUBJECT")
   txtAnnWish.Text = SASDGetValue(gSaSc, lngSout, "ANN_WISH")
   txtAnnErnAmt.Text = SASDGetValue(gSaSc, lngSout, "ANN_ERN_AMT")
   txtAnnShowPlace.Text = SASDGetValue(gSaSc, lngSout, "ANN_SHOW_PLACE")
   txtAnnShowPlaceby.Text = SASDGetValue(gSaSc, lngSout, "ANN_SHOW_PLACE_BY")
   txtAnnAuctionPlace.Text = SASDGetValue(gSaSc, lngSout, "ANN_AUCTION_PLACE")
   
   sTemp = SASDGetValue(gSaSc, lngSout, "ANN_AUCTION_DATETIME")
   If sTemp <> "" Then
      MskDate(CONST_DATE_AUCTION).Text = ThaiDate(left$(sTemp, 10), , True)
      mskAuctionTime.Text = Mid$(sTemp, 12, 5)
   End If
   
   cboAnnSignName.Text = SASDGetValue(gSaSc, lngSout, "ANN_SIGN_NAME")
   txtAnnPosition.Text = SASDGetValue(gSaSc, lngSout, "ANN_SIGN_POS")
   txtAnnRemark.Text = SASDGetValue(gSaSc, lngSout, "ANN_REMARK")
   
   txtSubGov.Text = SASDGetValue(gSaSc, lngSout, "NOTE_ORG_PART")
   txtNoteSubject.Text = SASDGetValue(gSaSc, lngSout, "NOTE_SUBJECT")
   txtNoteInform.Text = SASDGetValue(gSaSc, lngSout, "NOTE_INFORM")
   txtNoteApprDesc.Text = SASDGetValue(gSaSc, lngSout, "NOTE_APPR_DESC")
   MskDate(CONST_DATE_NOTE_APPR).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "NOTE_APPR_DATE"), , True)
   txtNoteApprProcDesc.Text = SASDGetValue(gSaSc, lngSout, "NOTE_APPR_PROC_DESC")
   txtNoteApprProcAmt.Text = SASDGetValue(gSaSc, lngSout, "NOTE_APPR_PROC_AMT")
   txtNoteCostAmt.Text = SASDGetValue(gSaSc, lngSout, "NOTE_COST_AMT")
   txtNoteBidderName.Text = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_NAME")
   txtNoteBidderNo.Text = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_NO")
   txtNoteBidderMoo.Text = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_MOO")
   txtNoteBidderRoad.Text = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_ROAD")
   txtNoteBidderTumbon.Text = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_TUMBON")
   txtNoteBidderAmphur.Text = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_AMPHUR")
   sTemp = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PROVINCE")
   If sTemp <> "" Then
      If IsComboContain(cboNoteBidderProvince, sTemp) Then
         cboNoteBidderProvince.Text = sTemp
      End If
   End If
   txtNoteBidderPrice.Text = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PRICE")
   cboNoteSignName.Text = SASDGetValue(gSaSc, lngSout, "NOTE_SIGN_NAME")
   txtNoteSignPos.Text = SASDGetValue(gSaSc, lngSout, "NOTE_SIGN_POS")
   
   sTemp = SASDGetValue(gSaSc, lngSout, "")
   
   txtCancelAllReason.Text = SASDGetValue(gSaSc, lngSout, "CANCEL_ANN_REASON")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_OFF_DISPOSAL_D_ID, "OFF_DISPOSAL_D_ID")
      Call .SetValue(GCOL.C_JN5_ID, "JN5_ID")
      Call .SetValue(GCOL.C_JN5_ORG_ID, "JN5_ORG_ID")
      Call .SetValue(GCOL.C_JN5_ORG_CODE, "JN5_ORG_CODE")
      Call .SetValue(GCOL.C_JN5_ORG_SUBCODE, "JN5_ORG_SUBCODE")
      Call .SetValue(GCOL.C_JN5_ORG_NAME, "JN5_ORG_NAME")
      Call .SetValue(GCOL.C_JN5_BUDGET_TYPE, "JN5_BUDGET_TYPE")
      Call .SetValue(GCOL.C_JN5_DOC_NO, "JN5_DOC_NO")
      Call .SetValue(GCOL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
      Call .SetValue(GCOL.C_JN5_BUDGET_YEAR, "JN5_BUDGET_YEAR")
      Call .SetValue(GCOL.C_JN5_FLAG_YEARLY, "JN5_FLAG_YEARLY")
      Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")
      Call .SetValue(GCOL.C_OFF_P126_ID, "OFF_P126_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
      Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
      Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
      Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
      Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(GCOL.C_PRICE_MIN, "PRICE_MIN")
      Call .SetValue(GCOL.C_PRICE_SALES, "PRICE_SALES")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_CANCEL_ANN_FLAG_D, "CANCEL_ANN_FLAG_D")
      Call .SetValue(GCOL.C_CANCEL_ANN_REASON_D, "CANCEL_ANN_REASON_D")
      Call .SetValue(GCOL.C_FIX_PRICE_FLAG, "FIX_PRICE_FLAG")
      Call .SetValue(GCOL.C_DENY_FLAG, "DENY_FLAG")

      For i = 1 To lngRowCount
         
         pData(GCOL.C_ORDER_NO) = i
         
         pData(GCOL.C_OFF_DISPOSAL_D_ID) = .GetValue(GCOL.C_OFF_DISPOSAL_D_ID)
         pData(GCOL.C_JN5_ID) = .GetValue(GCOL.C_JN5_ID)
         pData(GCOL.C_JN5_ORG_ID) = .GetValue(GCOL.C_JN5_ORG_ID)
         pData(GCOL.C_JN5_ORG_CODE) = .GetValue(GCOL.C_JN5_ORG_CODE)
         pData(GCOL.C_JN5_ORG_SUBCODE) = .GetValue(GCOL.C_JN5_ORG_SUBCODE)
         pData(GCOL.C_JN5_ORG_NAME) = .GetValue(GCOL.C_JN5_ORG_NAME)
         pData(GCOL.C_JN5_BUDGET_TYPE) = .GetValue(GCOL.C_JN5_BUDGET_TYPE)
         pData(GCOL.C_JN5_DOC_NO) = .GetValue(GCOL.C_JN5_DOC_NO)
         pData(GCOL.C_JN5_DOC_DATE) = .GetValue(GCOL.C_JN5_DOC_DATE)
         pData(GCOL.C_JN5_BUDGET_YEAR) = .GetValue(GCOL.C_JN5_BUDGET_YEAR)
         pData(GCOL.C_JN5_FLAG_YEARLY) = .GetValue(GCOL.C_JN5_FLAG_YEARLY)
         pData(GCOL.C_JN5_D_ID) = .GetValue(GCOL.C_JN5_D_ID)
         pData(GCOL.C_OFF_P126_ID) = .GetValue(GCOL.C_OFF_P126_ID)
         pData(GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(GCOL.C_OFF_EQ_TYPE_ID)
         pData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         pData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         pData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
         pData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         pData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         pData(GCOL.C_OFF_EQ_ID) = .GetValue(GCOL.C_OFF_EQ_ID)
         pData(GCOL.C_OFF_EQ_NO) = .GetValue(GCOL.C_OFF_EQ_NO)
         pData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
         pData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
         pData(GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(GCOL.C_OFF_EQ_SERIAL_NO)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
         pData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         pData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)
         pData(GCOL.C_UNIT_PRICE) = .GetValue(GCOL.C_UNIT_PRICE)
         
         pData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_LAST_SALES_PRICE) = Format_Number(.GetValue(GCOL.C_LAST_SALES_PRICE))
         pData(GCOL.C_CURRENT_PRICE) = Format_Number(.GetValue(GCOL.C_CURRENT_PRICE))
         '---
         pData(GCOL.C_PRICE_MIN) = .GetValue(GCOL.C_PRICE_MIN)
         pData(GCOL.C_PRICE_MIN_DISP) = Format_Number(pData(GCOL.C_PRICE_MIN))
         '---
         pData(GCOL.C_PRICE_SALES) = Format_Number(.GetValue(GCOL.C_PRICE_SALES))
         
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         pData(GCOL.C_CANCEL_ANN_FLAG_D) = .GetValue(GCOL.C_CANCEL_ANN_FLAG_D)
         pData(GCOL.C_CANCEL_ANN_REASON_D) = .GetValue(GCOL.C_CANCEL_ANN_REASON_D)
         pData(GCOL.C_FIX_PRICE_FLAG) = .GetValue(GCOL.C_FIX_PRICE_FLAG)
         pData(GCOL.C_DENY_FLAG) = .GetValue(GCOL.C_DENY_FLAG)
         
         If pData(GCOL.C_CANCEL_ANN_FLAG_D) = FLAG_Y Then
            pData(GCOL.C_CANCEL_ANN_FLAG_DISP) = CONST_Y_DETAIL
         Else
            pData(GCOL.C_CANCEL_ANN_FLAG_DISP) = CONST_N_DETAIL
         End If

         mCArray.Add pData
      
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   Call Decode_SetStatusCaption
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   DeleteData = False
   
   mServiceName = "E13_DelOffDisposal"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", mOffEqDisID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function AddCommonVars(gSaSc As SASc_5, lngSin As Long) As Boolean
   On Error GoTo ErrHandle

   Dim in_Org_ID As String
   Dim in_BUDGET_TYPE As String
   Dim in_DOC_DATE As String
   Dim in_BUDGET_YEAR As String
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

   Dim in_CANCEL_ANN_FLAG As String
   Dim in_CANCEL_ANN_REASON As String

   Dim in_USER_NAME As String

   Dim iComm As Integer
   Dim iOrder As Integer

   in_Org_ID = mDisDocOrgId
   If in_Org_ID = "" Then
      in_Org_ID = gUser.ORG_ID
   End If

   in_BUDGET_TYPE = gCurrBudgetEquipType
   in_DOC_DATE = DateDMY2YMD(MskDate(CONST_DATE_DOC).Text)
   in_BUDGET_YEAR = Trim$(txtBudgerYear.Text)
   in_BID_TYPE = get_optBidType()

   'รายละเอียดประกาศขายทอดตลาด
   in_ANN_SUBJECT = Trim$(txtAnnSubject.Text)
   in_ANN_WISH = Trim$(txtAnnWish.Text)
   in_ANN_ERN_AMT = Trim$(UnFormat_Number(txtAnnErnAmt.Text))
   in_ANN_SHOW_PLACE = Trim$(txtAnnShowPlace.Text)
   in_ANN_SHOW_PLACE_BY = Trim$(txtAnnShowPlaceby.Text)
   in_ANN_AUCTION_PLACE = Trim$(txtAnnAuctionPlace.Text)
   in_ANN_SIGN_NAME = Trim$(cboAnnSignName.Text)
   in_ANN_SIGN_POS = Trim$(txtAnnPosition.Text)
   in_ANN_REMARK = Trim$(txtAnnRemark.Text)
   If MskDate(CONST_DATE_AUCTION).Text <> gConstMskDate Then
      in_ANN_AUCTION_DATETIME = DateDMY2YMD(MskDate(CONST_DATE_AUCTION).Text) & " " & Replace(mskAuctionTime.Text, "_", "0") & ":00"
   End If

   'บันทึกข้อความตกลงราคา
   in_NOTE_ORG_PART = Trim$(txtSubGov.Text)
   in_NOTE_SUBJECT = Trim$(txtNoteSubject.Text)
   in_NOTE_INFORM = Trim$(txtNoteInform.Text)
   in_NOTE_APPR_DESC = Trim$(txtNoteApprDesc.Text)
   in_NOTE_APPR_DATE = DateDMY2YMD(MskDate(CONST_DATE_NOTE_APPR).Text)
   in_NOTE_APPR_PROC_DESC = Trim$(txtNoteApprProcDesc.Text)
   in_NOTE_APPR_PROC_AMT = Format_Number(Trim$(txtNoteApprProcAmt.Text), 0, False)
   in_NOTE_COST_AMT = Format_Number(Trim$(txtNoteCostAmt.Text), 2, False)

   in_NOTE_BIDDER_NAME = Trim$(txtNoteBidderName.Text)
   in_NOTE_BIDDER_NO = Trim$(txtNoteBidderNo.Text)
   in_NOTE_BIDDER_MOO = Trim$(txtNoteBidderMoo.Text)
   in_NOTE_BIDDER_ROAD = Trim$(txtNoteBidderRoad.Text)
   in_NOTE_BIDDER_TUMBON = Trim$(txtNoteBidderTumbon.Text)
   in_NOTE_BIDDER_AMPHUR = Trim$(txtNoteBidderAmphur.Text)
   in_NOTE_BIDDER_PROVINCE = Trim$(cboNoteBidderProvince.Text)
   in_NOTE_BIDDER_PRICE = Format_Number(Trim$(txtNoteBidderPrice.Text), 2, False)
   in_NOTE_SIGN_NAME = Trim$(cboNoteSignName.Text)
   in_NOTE_SIGN_POS = Trim$(txtNoteSignPos.Text)

   in_CANCEL_ANN_FLAG = IIf(chkCancelAll.value = vbChecked, FLAG_Y, FLAG_N)
   in_CANCEL_ANN_REASON = Trim$(txtCancelAllReason.Text)

   in_USER_NAME = gUser.UserName

   'ADD VARIABLE(s) ---------------------------------
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mOffEqDislNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", in_BUDGET_TYPE) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BID_TYPE", in_BID_TYPE) Then GoTo BEFORE_EXIT
   
   'รายชื่อคณะกรรมการ
   iOrder = 1
   For iComm = Committee.M_1 To Committee.M_3
      If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE_MIN" & iOrder, Trim$(cboCommittee(iComm).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "POSITION_MIN" & iOrder, Trim$(txtCommitteePos(iComm).Text)) Then GoTo BEFORE_EXIT
      iOrder = iOrder + 1
   Next iComm
   iOrder = 1
   For iComm = Committee.S_1 To Committee.S_3
      If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE_SALES" & iOrder, Trim$(cboCommittee(iComm).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "POSITION_SALES" & iOrder, Trim$(txtCommitteePos(iComm).Text)) Then GoTo BEFORE_EXIT
      iOrder = iOrder + 1
   Next iComm
   
   If Not SASDAddVar(gSaSc, lngSin, "ANN_SUBJECT", in_ANN_SUBJECT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_WISH", in_ANN_WISH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_ERN_AMT", in_ANN_ERN_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_SHOW_PLACE", in_ANN_SHOW_PLACE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_SHOW_PLACE_BY", in_ANN_SHOW_PLACE_BY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_AUCTION_PLACE", in_ANN_AUCTION_PLACE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_AUCTION_DATETIME", in_ANN_AUCTION_DATETIME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_SIGN_NAME", in_ANN_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_SIGN_POS", in_ANN_SIGN_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ANN_REMARK", in_ANN_REMARK) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_ORG_PART", in_NOTE_ORG_PART) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_SUBJECT", in_NOTE_SUBJECT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_INFORM", in_NOTE_INFORM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_APPR_DESC", in_NOTE_APPR_DESC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_APPR_DATE", in_NOTE_APPR_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_APPR_PROC_DESC", in_NOTE_APPR_PROC_DESC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_APPR_PROC_AMT", in_NOTE_APPR_PROC_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_COST_AMT", in_NOTE_COST_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_BIDDER_NAME", in_NOTE_BIDDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_BIDDER_NO", in_NOTE_BIDDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_BIDDER_MOO", in_NOTE_BIDDER_MOO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_BIDDER_ROAD", in_NOTE_BIDDER_ROAD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_BIDDER_TUMBON", in_NOTE_BIDDER_TUMBON) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_BIDDER_AMPHUR", in_NOTE_BIDDER_AMPHUR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_BIDDER_PROVINCE", in_NOTE_BIDDER_PROVINCE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_BIDDER_PRICE", in_NOTE_BIDDER_PRICE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_SIGN_NAME", in_NOTE_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_SIGN_POS", in_NOTE_SIGN_POS) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", in_USER_NAME) Then GoTo BEFORE_EXIT
   
   'In Case Of Common ------------------------------------
   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", CStr(mCArray.ItemCount)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVarPipe(gSaSc, lngSin, "JN5_D_ID", mCArray, GCOL.C_JN5_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "OFF_EQ_ID", mCArray, GCOL.C_OFF_EQ_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "PRICE_MIN", mCArray, GCOL.C_PRICE_MIN) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "REMARK", mCArray, GCOL.C_REMARK) Then GoTo BEFORE_EXIT
   
   AddCommonVars = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCommonVars")
   Err.Raise gErrhandler.LastErrNo, "AddCommonVars", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   lngSin = gSaSc.SASDAlloc
   mServiceName = "E13_InsOffDisposal"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   mOffEqDisID = SASDGetValue(gSaSc, lngSout, "OFF_DISPOSAL_ID")

   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   '---- Precondition
   Dim in_CANCEL_ANN As String
   Dim in_CANCEL_ANN_REASON As String
   
   in_CANCEL_ANN = IIf(chkCancelAll.value = vbChecked, FLAG_Y, FLAG_N)
   in_CANCEL_ANN_REASON = Trim$(txtCancelAllReason.Text)
   
   UpdateData = False
   
   lngSin = gSaSc.SASDAlloc
   mServiceName = "E13_UpdOffDisposal"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", mOffEqDisID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "CANCEL_ANN_FLAG", in_CANCEL_ANN) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CANCEL_ANN_REASON", in_CANCEL_ANN_REASON) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVarPipe(gSaSc, lngSin, "OFF_DISPOSAL_D_ID", mCArray, GCOL.C_OFF_DISPOSAL_D_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVarPipe(gSaSc, lngSin, "CANCEL_ANN_FLAG_D", mCArray, GCOL.C_CANCEL_ANN_FLAG_D) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "CANCEL_ANN_REASON_D", mCArray, GCOL.C_CANCEL_ANN_REASON_D) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

'------------------------------------------------------
' END OF SERVICE CALLER
'------------------------------------------------------

'------------------------------------------------------
' GRID DETAIL MANAGER
'------------------------------------------------------
Private Function InsertDetailData() As Boolean
   On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertDetailData")
   Err.Raise gErrhandler.LastErrNo, "InsertDetailData", gErrhandler.LastErrMsg
End Function

Private Function UpdateDetailData() As Boolean
   On Error GoTo ErrHandle

   Dim iRow As Long
   Dim pData(GCOL.C_COUNT) As String
   
   iRow = grdData.RowIndex(grdData.Row)
   
   If chkCancelAnnFlagD.value = 1 Then
      pData(GCOL.C_CANCEL_ANN_FLAG_D) = CONST_Y
      pData(GCOL.C_CANCEL_ANN_FLAG_DISP) = CONST_Y_DETAIL
   Else
      pData(GCOL.C_CANCEL_ANN_FLAG_D) = CONST_N
      pData(GCOL.C_CANCEL_ANN_FLAG_DISP) = CONST_N_DETAIL
   End If
   
   pData(GCOL.C_PRICE_MIN) = Trim$(txtPrice_Min.Text)
   pData(GCOL.C_PRICE_SALES) = Trim$(txtPrice_Sale.Text)
   pData(GCOL.C_REMARK) = Trim$(txtREMARK.Text)
   pData(GCOL.C_CANCEL_ANN_REASON_D) = Trim$(txtCancelAnnReason.Text)

   mCArray(iRow, GCOL.C_PRICE_MIN) = UnFormat_Number(pData(GCOL.C_PRICE_MIN))
   mCArray(iRow, GCOL.C_PRICE_MIN_DISP) = pData(GCOL.C_PRICE_MIN)
   mCArray(iRow, GCOL.C_PRICE_SALES) = Format_Number(pData(GCOL.C_PRICE_SALES), 2, True)
      
   mCArray(iRow, GCOL.C_CANCEL_ANN_FLAG_DISP) = pData(GCOL.C_CANCEL_ANN_FLAG_DISP)
   mCArray(iRow, GCOL.C_CANCEL_ANN_FLAG_D) = pData(GCOL.C_CANCEL_ANN_FLAG_D)
   mCArray(iRow, GCOL.C_REMARK) = pData(GCOL.C_REMARK)
   mCArray(iRow, GCOL.C_CANCEL_ANN_REASON_D) = pData(GCOL.C_CANCEL_ANN_REASON_D)
      
   mCGridEx.RefreshRowIndex iRow
   
   UpdateDetailData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateDetailData")
   Err.Raise gErrhandler.LastErrNo, "UpdateDetailData", gErrhandler.LastErrMsg
End Function

Private Function DeleteDetailData() As Boolean
   On Error GoTo ErrHandle

   Dim iRow As Integer: iRow = grdData.RowIndex(grdData.Row)
   
   mCArray.Remove (iRow)
   mCGridEx.Rebind
   
   Call ReorderSeq
   Call FillDetail

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteDetailData")
   Err.Raise gErrhandler.LastErrNo, "DeleteDetailData", gErrhandler.LastErrMsg
End Function
'------------------------------------------------------
' END GRID DETAIL MANAGER
'------------------------------------------------------

Private Function IsDocEditable() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long

   'หาพบว่ามี P126_ID แล้ว จะไม่สามารถแก้ไขเอกสารอีกได้
   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_OFF_P126_ID) <> "" Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   IsDocEditable = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsDocEditable")
   Err.Raise gErrhandler.LastErrNo, "IsDocEditable", gErrhandler.LastErrMsg
End Function

'Experiment Function
Private Function IsComboContain(ByVal pCbo As ComboBox, ByVal pStr As String) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long

   For i = 0 To pCbo.ListCount
      If pCbo.List(i) = pStr Then
         IsComboContain = True
         GoTo BEFORE_EXIT
      End If
   Next i
   
   IsComboContain = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsComboContain")
   Err.Raise gErrhandler.LastErrNo, "IsComboContain", gErrhandler.LastErrMsg
End Function

Private Function Validate_Committe(Committees() As ComboSelect) As Boolean
   On Error GoTo ErrHandle

   Dim lngCommU As Long
   Dim lngCommL As Long
   Dim i As Long, j As Long
   Dim Sample As ComboSelect
   
   For i = lngCommL To lngCommU
      Set Sample = Committees(i)
      If Sample Is Nothing Then GoTo NEXT_CTRL

      For j = i + 1 To lngCommU
         If Sample.Text = Committees(j) Then
            GoTo BEFORE_EXIT
         End If
      Next j

NEXT_CTRL:
   Next i
   
   Validate_Committe = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Committe")
   Err.Raise gErrhandler.LastErrNo, "Validate_Committe", gErrhandler.LastErrMsg
End Function

Private Function CheckCommitteeMinSaleDup(Optional ByRef retMsg As String = "") As Boolean
   On Error GoTo ErrHandle
   Dim blnDup As Boolean
   Dim strMsg As String
   
   Dim Committees(0 To 5) As ComboSelect
   Set Committees(0) = cboCommittee
   Set Committees(1) = cboCommittee
   Set Committees(2) = cboCommittee
   Set Committees(3) = cboCommittee
   Set Committees(4) = cboCommittee
   Set Committees(5) = cboCommittee
   
   If Not Validate_Committe(Committees) Then
      strMsg = "ข้อมูลไม่ถูกต้อง ชื่อกรรมการประเมินราคาขั้นต่ำและชื่อกรรมการขายทอดตลาด ซ้ำกันทั้งหมดไม่ได้"
      CheckCommitteeMinSaleDup = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckCommitteeMinSaleDup")
   Err.Raise gErrhandler.LastErrNo, "CheckCommitteeMinSaleDup", gErrhandler.LastErrMsg
End Function

Private Function CheckHaveHwnd(pHwnd As Long) As Boolean
   On Error GoTo ErrHandle
   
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
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckHaveHwnd")
   Err.Raise gErrhandler.LastErrNo, "CheckHaveHwnd", gErrhandler.LastErrMsg
End Function

Private Sub ClearDetail()
   On Error GoTo ErrHandle

   txtOffEq_Code.Text = ""
   txtOffEq_Name.Text = ""
   txtOffEq_TypeCode.Text = ""
   txtOffEq_TypeCode.tag = ""
   txtOffEq_TypeName.Text = ""
   
   txtOffEqNo.Text = ""
   
   txtLast_Sale_Price.Text = ""
   txtQuantity.Text = ""
   txtCurrent_Price.Text = ""
   
   Call FillTotalPriceSale(True)
   
   txtPrice_Sale.Text = ""
   txtPrice_Min.Text = ""
   
   txtREMARK.Text = ""
   
   chkCancelAnnFlagD.value = vbUnchecked
   txtCancelAnnReason.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call mCArray.Clear
   Call mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(bClearID As Boolean, Optional bClearDocNo As Boolean = False)
   On Error GoTo ErrHandle

   If bClearID Then
      mOffEqDisID = ""
   End If
   
   If bClearDocNo Then
      txtDocNo.Text = ""
   End If
   
   mOffEqDislNo = ""
   mDisDocStatus = ""
   mBudgetType = ""
   
   Call Decode_SetStatusCaption
      
   '#--- Master
   MskDate(CONST_DATE_DOC).Text = gConstMskDate
   txtBudgerYear.Text = ""
   
   chkCancelAll.value = vbUnchecked
   txtCancelAllReason.Locked = True
   txtCancelAllReason.Text = ""
   
   '#----------------------------
   'fraGrid
   Call ClearDetail
   
   '#----------------------------
   'fraTab2_Commit
   Dim iComm As Integer
   For iComm = Committee.M_1 To Committee.S_3
      cboCommittee(iComm).Text = ""
      txtCommitteePos(iComm).Text = ""
   Next iComm
   
   '#----------------------------
   'fraTab3_Gov
   txtSubGov.Text = ""
   
   mskOrgCode.Text = gConstOrgAddressFormat
   txtOrgName.Text = ""
   
   txtNoteSubject.Text = ""
   txtNoteInform.Text = ""
   txtNoteApprDesc.Text = ""
   MskDate(CONST_DATE_NOTE_APPR).Text = gConstMskDate
   txtNoteApprProcDesc.Text = ""
   txtNoteApprProcAmt.Text = ""
   txtNoteCostAmt.Text = ""
   txtNoteBidderName.Text = ""
   txtNoteBidderNo.Text = ""
   txtNoteBidderNo.Text = ""
   txtNoteBidderRoad.Text = ""
   txtNoteBidderTumbon.Text = ""
   txtNoteBidderAmphur.Text = ""

   cboNoteBidderProvince.listindex = -1
   
   txtNoteBidderPrice.Text = ""
   cboNoteSignName.Text = ""
   txtNoteSignPos.Text = ""
   
   '#----------------------------
   'fraTab4_Doc
   txtAnnSubject.Text = ""
   txtAnnWish.Text = ""
   txtAnnErnAmt.Text = ""
   txtAnnShowPlace.Text = ""
   txtAnnShowPlaceby.Text = ""
   txtAnnAuctionPlace.Text = ""
      
   MskDate(CONST_DATE_AUCTION).Text = gConstMskDate
   mskAuctionTime.Text = gConstMskTimeColon
   
   cboAnnSignName.Text = ""
   txtAnnPosition.Text = ""
   txtAnnRemark.Text = ""
   
   'Doc History ------------------
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle

   Me.tag = mObjectCode
   
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind.tag = gE8_CMD_SERACH
   
   cmdPrintMin.tag = gE8_CMD_PRINT & "-MIN"
   cmdPrint.tag = gE8_CMD_PRINT & ""
   cmdPrintPayout.tag = gE8_CMD_PRINT & "-PAYOUT"
   
   Call SetTagPermission(Me, mObjectCode, True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Function DecodeBidType(ByVal bidType As String) As Boolean
   On Error GoTo ErrHandle

   Select Case bidType
      Case CStr(CONST_OPT_TYPE_DEAL + 1)
         lblStampDate.Caption = "วันที่บันทึกข้อความ"
         lblDocNo.Caption = "เลขที่บันทึกข้อความ"
      
         optBidType(CONST_OPT_TYPE_DEAL).value = True
         
         Call ShowDealTab
         
      Case CStr(CONST_OPT_TYPE_AUCTION + 1)
         lblStampDate.Caption = "วันที่ปิดประกาศ "
         lblDocNo.Caption = "เลขที่ประกาศ "
      
         optBidType(CONST_OPT_TYPE_AUCTION).value = True
         
         Call ShowAuctionTab
         
      Case Else
         Call clear_optBidType
   End Select
   
   fraTab1_Grid.Visible = True
   fraTab3_Gov.Visible = False
   fraTab2_Commit.Visible = False
   fraTab4_Doc.Visible = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeBidType")
   Err.Raise gErrhandler.LastErrNo, "DecodeBidType", gErrhandler.LastErrMsg
End Function

Private Sub FillDetail()
   On Error GoTo ErrHandle
   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearDetail
      GoTo BEFORE_EXIT
   End If
   
   txtOffEq_Code.Text = Trim$(mCArray(iRow, GCOL.C_ASSET_OFF_EQ_CODE))
   txtOffEq_Name.Text = Trim$(mCArray(iRow, GCOL.C_ASSET_OFF_EQ_NAME))
   
   txtOffEq_TypeCode.Text = Trim$(mCArray(iRow, GCOL.C_OFF_EQ_TYPE_CODE))
   txtOffEq_TypeName.Text = Trim$(mCArray(iRow, GCOL.C_OFF_EQ_TYPE_NAME))
   
   txtOffEqNo.Text = Trim$(mCArray(iRow, GCOL.C_OFF_EQ_NO))
   
   txtLast_Sale_Price.Text = Format_Number(mCArray(iRow, GCOL.C_LAST_SALES_PRICE), 2, True)
   txtQuantity.Text = Format_Number(mCArray(iRow, GCOL.C_QUANTITY), 0, True)
   txtCurrent_Price.Text = Format_Number(mCArray(iRow, GCOL.C_CURRENT_PRICE), 2, True)
   
   Call FillTotalPriceSale
   
   txtPrice_Sale.Text = Format_Number(mCArray(iRow, GCOL.C_PRICE_SALES), 2, True)
   txtPrice_Min.Text = Format_Number(mCArray(iRow, GCOL.C_PRICE_MIN), 2, True)
   
   txtREMARK.Text = mCArray(iRow, GCOL.C_REMARK)
   txtCancelAnnReason.Text = Trim$(mCArray(iRow, GCOL.C_CANCEL_ANN_REASON_D))
   
   If (Trim$(mCArray(iRow, GCOL.C_CANCEL_ANN_FLAG_D)) = CONST_Y) Then
      chkCancelAnnFlagD.value = vbChecked
   Else
      chkCancelAnnFlagD.value = vbUnchecked
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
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
               totPrice = totPrice + modUtil.ToDbl(mCArray(i, GCOL.C_PRICE_SALES))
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

Private Sub InitGrid()
   On Error GoTo ErrHandle

   Dim colNew As JSColumn
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter) 'C_ORDER_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่จน.5", 2, jgexAlignLeft) 'C_JN5_DOC_NO
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 3, jgexAlignLeft) 'C_OFF_EQ_TYPE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft) 'C_OFF_EQ_TYPE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำนักงาน", 3, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 3, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignRight) 'C_QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 3, jgexAlignRight) 'C_PRICE_MIN
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight) 'C_CURRENT_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight) 'C_LAST_SALES_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาด", 3, jgexAlignRight) 'C_PRICE_SALE
      
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter) 'C_CANCEL_ANN_FLAG_D
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลที่ยกเลิก", 5, jgexAlignLeft) 'C_CANCEL_ANN_REASON_D
   
   m_TotalWidth = 18
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadJN5_ToGrid(pArrayAction As CgrdArray) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long, j As Long
   Dim pData(GCOL.C_COUNT - 1) As String
   Dim iSeqNo As Long, lngCountRow As Long
   
   LoadJN5_ToGrid = False
   
   lngCountRow = 0
   iSeqNo = mCArray.ItemCount
   For i = 1 To pArrayAction.ItemCount
      If val(pArrayAction.data(i, D06i_GCOL.C_CHECKBOX)) = CHK_FALSE Then
         GoTo NEXT_RECORD
      End If
   
      iSeqNo = iSeqNo + 1
      
      pData(GCOL.C_ORDER_NO) = iSeqNo

      pData(GCOL.C_OFF_DISPOSAL_D_ID) = ""

      pData(GCOL.C_JN5_D_ID) = Trim$(pArrayAction(i, D06i_GCOL.C_JN5_D_ID))
      pData(GCOL.C_JN5_DOC_NO) = Trim$(pArrayAction(i, D06i_GCOL.C_DOC_NO))
      pData(GCOL.C_JN5_DOC_DATE) = Trim$(pArrayAction(i, D06i_GCOL.C_DOC_DATE))

      pData(GCOL.C_OFF_EQ_MAKE_ID) = ""
      pData(GCOL.C_OFF_EQ_MAKE_CODE) = Trim$(pArrayAction(i, D06i_GCOL.C_OFF_EQ_MAKE_CODE))
      pData(GCOL.C_OFF_EQ_MAKE_NAME) = Trim$(pArrayAction(i, D06i_GCOL.C_OFF_EQ_MAKE_NAME))

      pData(GCOL.C_ASSET_OFF_EQ_CODE) = Trim$(pArrayAction(i, D06i_GCOL.C_ASSET_OFF_EQ_CODE))
      pData(GCOL.C_ASSET_OFF_EQ_NAME) = Trim$(pArrayAction(i, D06i_GCOL.C_ASSET_OFF_EQ_NAME))

      pData(GCOL.C_QUANTITY) = Format_Number(Trim$(pArrayAction(i, D06i_GCOL.C_QUANTITY)), 0, True)
      pData(GCOL.C_CURRENT_PRICE) = Format_Number(Trim$(pArrayAction(i, D06i_GCOL.C_CURRENT_PRICE)), 2, True)
      pData(GCOL.C_LAST_SALES_PRICE) = Format_Number(Trim$(pArrayAction(i, D06i_GCOL.C_LAST_SALES_PRICE)), 2, True)
      
      pData(GCOL.C_OFF_EQ_TYPE_CODE) = pArrayAction(i, D06i_GCOL.C_OFF_EQ_TYPE_CODE)
      pData(GCOL.C_OFF_EQ_TYPE_NAME) = pArrayAction(i, D06i_GCOL.C_OFF_EQ_TYPE_NAME)
      
      pData(GCOL.C_OFF_EQ_ID) = pArrayAction(i, D06i_GCOL.C_OFF_EQ_ID)
      pData(GCOL.C_OFF_EQ_NO) = pArrayAction(i, D06i_GCOL.C_OFF_EQ_NO)

      pData(GCOL.C_PRICE_MIN) = "0.00"
      pData(GCOL.C_PRICE_SALES) = "0.00"
      
      If pData(GCOL.C_JN5_DOC_DATE) <> "" Then
         mJN5_DocDate = pData(GCOL.C_JN5_DOC_DATE)
      End If
      
      'ไม่พบ เอกสารซ้ำ
      If mCArray.FindItem(GCOL.C_JN5_D_ID, pData(GCOL.C_JN5_D_ID)) = 0 Then
         mCArray.Add pData
      End If

NEXT_RECORD:
   Next i
   
   mCGridEx.Rebind
   LoadJN5_ToGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadJN5_ToGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadJN5_ToGrid", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(ErrCode As Long, ByVal pReportCode As String) As Boolean
   On Error GoTo ErrHandle

   Dim clsReport As clsReport
   PrintReport = False
   Set clsReport = New ClsRptEMSFD06
   Load frmPreview
      
   Set clsReport.VSPrinter = frmPreview.mSVSP
   Call clsReport.AddParam(gUser.ORG_ID, "ORG_ID")
   Call clsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call clsReport.AddParam(Trim$(mOffEqDislNo), "DOC_NO")
   Call clsReport.AddParam(mOffEqDisID, "OFF_DISPOSAL_ID")
   Call clsReport.AddParam(gConst_EXACTLY_METHOD_ID, "SERVICE_OPTION")
   Call clsReport.AddParam(GET_OFF_EQ_PROCESS_OPT_D06, "PROCESS_OPTION")
   Call clsReport.AddParam("CONST_D06_DISPOSAL_METHOD_ID", "DISPOSAL_METHOD_ID")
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

Private Sub ReorderSeq()
   On Error GoTo ErrHandle

   Dim i As Long
   For i = 1 To mCArray.ItemCount
      mCArray(i, GCOL.C_ORDER_NO) = i
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReorderSeq")
   Err.Raise gErrhandler.LastErrNo, "ReorderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub Decode_SetStatusCaption()
   On Error GoTo ErrHandle
   Dim DecodedDocStatus As String
   
   Select Case mDisDocStatus
      Case CONST_DRAFT
         DecodedDocStatus = "สร้างประกาศ"
      Case CONST_CANCELED
         DecodedDocStatus = "ยกเลิกประกาศ"
      Case CONST_DONE
         DecodedDocStatus = "จบการประมูลชำระเงินแล้ว"
      Case CONST_DENY
         DecodedDocStatus = "จบการประมูล (ผู้ซื้อไม่มารับของ)"
   End Select
   
   If mDisDocStatus = CONST_CANCELED Then
      chkCancelAll.value = vbChecked
   Else
      chkCancelAll.value = vbUnchecked
   End If

   lblDocStatus.Caption = "สถานะ : "
   If DecodedDocStatus <> "" Then
      lblDocStatus.Caption = lblDocStatus.Caption & DecodedDocStatus
   Else
      lblDocStatus.Caption = lblDocStatus.Caption & "-"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Decode_SetStatusCaption")
   Err.Raise gErrhandler.LastErrNo, "Decode_SetStatusCaption", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(enScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   Dim bMasterAddMode As Boolean: bMasterAddMode = (iMode = Add)
   Dim bGridNotEmpty As Boolean: bGridNotEmpty = (mCArray.ItemCount > 0)

   Select Case enScrMode
   
      Case Enum_ScrMode.Initial
      
         txtPrice_Min.Locked = True
         chkCancelAnnFlagD.enabled = False
         txtCancelAnnReason.Locked = True
         
         txtREMARK.Locked = True
      
         '--- Buttons ----
         cmdAddDetail.Visible = True: cmdAddDetail.enabled = False
         cmdEditDetail.Visible = True: cmdEditDetail.enabled = False
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.enabled = False
         
      Case Enum_ScrMode.Ready
         
         txtPrice_Min.Locked = False And bGridNotEmpty
         
         chkCancelAnnFlagD.enabled = True And bGridNotEmpty And Not bMasterAddMode
         txtCancelAnnReason.Locked = IIf(chkCancelAnnFlagD.value = vbChecked, False, True)
      
         txtREMARK.Locked = False
      
         '--- Buttons ----
         cmdAddDetail.Visible = True: cmdAddDetail.enabled = True
         cmdEditDetail.Visible = True: cmdEditDetail.enabled = bGridNotEmpty
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.enabled = bGridNotEmpty
         
      Case Enum_ScrMode.Add
         
         txtPrice_Min.Locked = True
         chkCancelAnnFlagD.enabled = False
         txtCancelAnnReason.Locked = True
         
         txtREMARK.Locked = True
         
         '--- Buttons ----
         cmdAddDetail.Visible = True: cmdAddDetail.enabled = True
         cmdEditDetail.Visible = True: cmdEditDetail.enabled = False
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.enabled = False
               
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

'fraTab2_Commit
Private Sub SetEnabled_CtrlTab2(ByVal bEnabled As Boolean)
   On Error GoTo ErrHandle
   Dim bLocked As Boolean: bLocked = Not bEnabled
   
   Dim iComm As Integer
   For iComm = Committee.M_1 To Committee.S_3
      cboCommittee(iComm).enabled = bEnabled
      txtCommitteePos(iComm).Locked = bLocked
   Next iComm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabled_CtrlTab2")
   Err.Raise gErrhandler.LastErrNo, "SetEnabled_CtrlTab2", gErrhandler.LastErrMsg
End Sub

'fraTab3_Gov
Private Sub SetEnabled_CtrlTab3(ByVal bEnabled As Boolean)
   On Error GoTo ErrHandle
   Dim bLocked As Boolean: bLocked = Not bEnabled
   
   txtSubGov.Locked = bLocked
   mskOrgCode.enabled = False
   cmdFindOrg.enabled = False
   txtOrgName.enabled = False
   txtTelNumber.enabled = False
   
   txtNoteSubject.Locked = bLocked
   txtNoteInform.Locked = bLocked
   
   txtNoteApprDesc.Locked = bLocked
   MskDate(CONST_DATE_NOTE_APPR).enabled = bEnabled
   cmdDate(CONST_DATE_NOTE_APPR).enabled = bEnabled
   
   txtNoteApprProcDesc.Locked = bLocked
   txtNoteApprProcAmt.Locked = bLocked
   txtNoteCostAmt.Locked = bLocked
   
   txtNoteBidderName.Locked = bLocked
   txtNoteBidderNo.Locked = bLocked
   txtNoteBidderMoo.Locked = bLocked
   txtNoteBidderRoad.Locked = bLocked
   txtNoteBidderTumbon.Locked = bLocked
   txtNoteBidderAmphur.Locked = bLocked
   cboNoteBidderProvince.enabled = bEnabled
   txtNoteBidderPrice.Locked = bLocked
   
   cboNoteSignName.enabled = bEnabled
   txtNoteSignPos.Locked = bLocked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabled_CtrlTab3")
   Err.Raise gErrhandler.LastErrNo, "SetEnabled_CtrlTab3", gErrhandler.LastErrMsg
End Sub

'fraTab4_Doc
Private Sub SetEnabled_CtrlTab4(ByVal bEnabled As Boolean)
   On Error GoTo ErrHandle
   Dim bLocked As Boolean: bLocked = Not bEnabled

   txtAnnSubject.Locked = bLocked
   txtAnnWish.Locked = bLocked
   txtAnnErnAmt.Locked = bLocked
   txtAnnShowPlace.Locked = bLocked
   txtAnnShowPlaceby.Locked = bLocked
   
   MskDate(CONST_DATE_AUCTION).enabled = bEnabled
   cmdDate(CONST_DATE_AUCTION).enabled = bEnabled
   
   txtAnnAuctionPlace.Locked = bLocked
   mskAuctionTime.enabled = bEnabled
   
   cboAnnSignName.enabled = bEnabled
   txtAnnPosition.Locked = bLocked
   txtAnnRemark.Locked = bLocked
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabled_CtrlTab4")
   Err.Raise gErrhandler.LastErrNo, "SetEnabled_CtrlTab4", gErrhandler.LastErrMsg
End Sub

Private Function SetLocalMode(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle

   Select Case enScrMode
   
      Case Enum_ScrMode.Initial
         txtBudgerYear.Locked = True
         
         optBidType(0).enabled = False
         optBidType(1).enabled = False
         
         MskDate(CONST_DATE_DOC).enabled = False
         cmdDate(CONST_DATE_DOC).enabled = False
         
         txtDocNo.Locked = False
         cmdFind.enabled = True And cBoolTag(cmdFind.tag)
         
         chkCancelAll.enabled = False
         txtCancelAllReason.Locked = True
         
         grdData.enabled = False
         
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
         cmdPrintNote.Visible = False: cmdPrintNote.enabled = False
         cmdPrintPayout.Visible = False: cmdPrintPayout.enabled = False
         
         '#----- Control in Each Tab
         Call SetEnabled_CtrlTab2(False)
         Call SetEnabled_CtrlTab3(False)
         Call SetEnabled_CtrlTab4(False)
         
      Case Enum_ScrMode.Ready
      
         txtBudgerYear.Locked = True
         
         optBidType(0).enabled = False
         optBidType(1).enabled = False
         
         MskDate(CONST_DATE_DOC).enabled = False
         cmdDate(CONST_DATE_DOC).enabled = False
         
         txtDocNo.Locked = False
         cmdFind.enabled = True And cBoolTag(cmdFind.tag)
         
         chkCancelAll.enabled = False
         txtCancelAllReason.Locked = True
         
         grdData.enabled = True
         
         cmdPrintMin.Visible = True: cmdPrintMin.enabled = cBoolTag(cmdPrintMin.tag)
         cmdPrintNote.Visible = True: cmdPrintNote.enabled = cBoolTag(cmdPrintNote.tag)
         cmdPrintPayout.Visible = True: cmdPrintPayout.enabled = cBoolTag(cmdPrintPayout.tag)
      
         '#----- Control in Each Tab
         Call SetEnabled_CtrlTab2(False)
         Call SetEnabled_CtrlTab3(False)
         Call SetEnabled_CtrlTab4(False)
      
      Case Enum_ScrMode.Add
         
         txtBudgerYear.Locked = False
         
         optBidType(0).enabled = True
         optBidType(1).enabled = True
         
         MskDate(CONST_DATE_DOC).enabled = True
         cmdDate(CONST_DATE_DOC).enabled = True
         
         txtDocNo.Locked = False
         cmdFind.enabled = False
         
         chkCancelAll.enabled = False
         txtCancelAllReason.Locked = True
         
         grdData.enabled = True
         
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
         cmdPrintNote.Visible = False: cmdPrintNote.enabled = False
         cmdPrintPayout.Visible = False: cmdPrintPayout.enabled = False
         
         '#----- Control in Each Tab
         Call SetEnabled_CtrlTab2(True)
         Call SetEnabled_CtrlTab3(True)
         Call SetEnabled_CtrlTab4(True)
         
      Case Enum_ScrMode.Edit
         
         txtBudgerYear.Locked = True
         
         optBidType(0).enabled = True
         optBidType(1).enabled = True
         
         MskDate(CONST_DATE_DOC).enabled = True
         cmdDate(CONST_DATE_DOC).enabled = True
         
         txtDocNo.Locked = False
         cmdFind.enabled = False
         
         chkCancelAll.enabled = True
         txtCancelAllReason.Locked = False
         
         grdData.enabled = True
         
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
         cmdPrintNote.Visible = False: cmdPrintNote.enabled = False
         cmdPrintPayout.Visible = False: cmdPrintPayout.enabled = False
         
         '#----- Control in Each Tab
         Call SetEnabled_CtrlTab2(True)
         Call SetEnabled_CtrlTab3(True)
         Call SetEnabled_CtrlTab4(True)
   End Select
   
   txtCreateUser.enabled = False
   txtCreateDate.enabled = False
   txtUpdateUser.enabled = False
   txtUpdateDate.enabled = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Function

Private Sub ShowAuctionTab()
   On Error GoTo ErrHandle

   stbAuction.Selected(0) = True
   stbAuction.Visible = True
      
   stbDeal.Selected(0) = True
   stbDeal.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowAuctionTab")
   Err.Raise gErrhandler.LastErrNo, "ShowAuctionTab", gErrhandler.LastErrMsg
End Sub

Private Sub ShowDealTab()
   On Error GoTo ErrHandle

   stbAuction.Selected(0) = True
   stbAuction.Visible = False
      
   stbDeal.Selected(0) = True
   stbDeal.Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowDealTab")
   Err.Raise gErrhandler.LastErrNo, "ShowDealTab", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpDocNo()
   On Error GoTo ErrHandle
   
   Dim frm As frmEMSSD06s
   Set frm = New frmEMSSD06s
   
   frm.in_SERVICE_OPTION = gConst_EXACTLY_METHOD_ID
   frm.in_DISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   frm.in_DOC_STATUS = "" ' ALL STATUS !!!
   frm.show (vbModal)
   
   If frm.gPopupResult = vbCancel Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True)
   
   mOffEqDisID = frm.gDISPOSAL_ID
   mDisDocOrgId = frm.gORG_ID
   
   If Not LoadData Then GoTo BEFORE_EXIT
   Call FillDetail
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpJN5_ForDisposal()
   On Error GoTo ErrHandle
   Dim sSearchOption As String
   Dim sServiceOption As String
   Dim frm As frmEMSSD06i
   
   Dim sTempArray As CgrdArray
   Set sTempArray = New CgrdArray
   
   Set frm = New frmEMSSD06i
   
   frm.lDisposalMethodID = gConstDISPOSAL_METHOD_ID_1
   frm.ProductType = mProductType
   frm.show vbModal
   
   If Not frm.gDialogResult = vbOK Then GoTo BEFORE_EXIT
   If Not frm.GetGridArray(sTempArray) Then GoTo BEFORE_EXIT
   If Not LoadJN5_ToGrid(sTempArray) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not sTempArray Is Nothing Then Set sTempArray = Nothing
   Exit Sub
ErrHandle:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not sTempArray Is Nothing Then Set sTempArray = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowDialogSearchDocNo")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
   On Error GoTo ErrHandle

   Validate_Detail = False
   Dim dblPrice As Double
   If Trim$(txtOffEq_TypeCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ครุภัณฑ์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOffEq_TypeCode.enabled Then txtOffEq_TypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If blncmdAdd Then
      If mCArray.FindItem(GCOL.C_ASSET_OFF_EQ_CODE, Trim$(txtOffEq_TypeCode.Text)) <> 0 Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "ครุภัณฑ์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cmdFindOrg.enabled Then cmdFindOrg.SetFocus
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

Private Function Validate_DocNo() As Boolean
   On Error GoTo ErrHandle

   Validate_DocNo = False

   Dim sBidTypeDesc As String
   sBidTypeDesc = IIf(get_optBidType = CStr(CONST_OPT_TYPE_AUCTION + 1), "ประกาศ", "บันทึกข้อความ")
   
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่" & sBidTypeDesc), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_DocNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Function Validate_GridData() As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim sMsg As String
   Dim sTempDisposalDate As String
   Dim sTempJN5Date As String
   
   Validate_GridData = False
   
   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดครุภัณฑ์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdData.Visible And grdData.enabled Then grdData.SetFocus
      GoTo BEFORE_EXIT
   End If

   For i = 1 To mCArray.ItemCount
      If val(Format_Number(mCArray(i, GCOL.C_PRICE_MIN), 2, False)) = 0 Then
         sMsg = "หมายเลขครุภัณฑ์ " & mCArray(i, GCOL.C_OFF_EQ_NO)
         Call GetResMsg(0, sMsg & " ข้อมูลไม่ถูกต้อง ราคาประเมินขั้นต่ำ ต้องมีค่ามากกว่า 0 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         grdData.Row = i
         If grdData.Visible And grdData.enabled Then grdData.SetFocus
         GoTo BEFORE_EXIT
      End If
   Next
   
   For i = 1 To mCArray.ItemCount
      If MskDate(0).Text <> gConstMskDate Then
         sTempDisposalDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
         sTempJN5Date = Replace(DateDMY2YMD(mCArray(i, GCOL.C_JN5_DOC_DATE)), "-", "")
         If val(sTempJN5Date) > val(sTempDisposalDate) Then
            Call GetResMsg(0, "วันที่ปิดประกาศ ต้องไม่น้อยกว่าวันที่ทำ จน.5 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If MskDate(0).enabled Then MskDate(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   Next
   
   Validate_GridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_GridData")
   Err.Raise gErrhandler.LastErrNo, "Validate_GridData", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle

   Dim cls As clsValidateCboOfficer
   Dim sTempDisDate As String
   Dim sTempBefDate As String
   Dim sTempAucDate As String
   Dim strCommDup As String
   Set cls = New clsValidateCboOfficer
   
   Dim sBidTypeDesc As String: sBidTypeDesc = IIf(get_optBidType = CONST_OPT_TYPE_AUCTION + 1, "ประกาศ", "บันทึกข้อความ")
   
   Validate_Master = False
  
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   
   If Not Validate_Year(txtBudgerYear, True) Then
      mLock.UnlockUI
      txtBudgerYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If MskDate(CONST_DATE_DOC).Text <> gConstMskDate Then
      If Not Validate_Date(MskDate(CONST_DATE_DOC).Text, False, , "วันที่" & sBidTypeDesc, , False) Then
         mLock.UnlockUI
         If MskDate(CONST_DATE_DOC).Visible And MskDate(CONST_DATE_DOC).enabled Then
            MskDate(CONST_DATE_DOC).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If Not Validate_Date_InBudgetYear(MskDate(CONST_DATE_DOC).Text, txtBudgerYear.Text) Then
         mLock.UnlockUI
         If MskDate(CONST_DATE_DOC).Visible And MskDate(CONST_DATE_DOC).enabled Then
            MskDate(CONST_DATE_DOC).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

   End If

   If MskDate(CONST_DATE_DOC).Text <> gConstMskDate Then
      sTempDisDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
      sTempBefDate = Replace(DateDMY2YMD(mJN5_DocDate), "-", "")
      If val(sTempBefDate) > val(sTempDisDate) Then
         Call GetResMsg(0, "วันที่ปิดประกาศ ต้องไม่น้อยกว่า วันที่จัดทำ จน.5 (" & mJN5_DocDate & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If

   End If

   If Not Validate_GridData Then GoTo BEFORE_EXIT
   
   '----------------------------- Validate Committee(s) -----------------------------
   'COMMITTEE_# --- Not Null Check
   Dim sRole As String
   Dim sRoleDesc As String
   Dim iComm As Integer
   For iComm = Committee.M_1 To Committee.S_3 '0 -> 5
      
      sRole = IIf(iComm = Committee.M_1 Or iComm = Committee.S_1, CONST_COMMITTEE_1_ROLE, CONST_COMMITTEE_ROLE)
      sRoleDesc = IIf(iComm <= Committee.M_3, "ประเมินราคาขั้นต่ำ", "ขายทอดตลาด")
      If iComm <> Committee.M_1 And iComm <> Committee.S_1 Then
         sRoleDesc = sRoleDesc & "ที่ "
         If iComm = Committee.M_2 Or iComm = Committee.S_2 Then
            sRoleDesc = sRoleDesc & "1"
         ElseIf iComm = Committee.M_3 Or iComm = Committee.S_3 Then
            sRoleDesc = sRoleDesc & "2"
         End If
      End If
      
      If Trim$(cboCommittee(iComm).Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, sRole & sRoleDesc), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbAuction.Selected(1) = True
         stbDeal.Selected(1) = True
         If cboCommittee(iComm).Visible And cboCommittee(iComm).enabled Then
            cboCommittee(iComm).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtCommitteePos(iComm).Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง" & sRole & sRoleDesc), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbAuction.Selected(1) = True
         stbDeal.Selected(1) = True
         If txtCommitteePos(iComm).Visible And txtCommitteePos(iComm).enabled Then
            txtCommitteePos(iComm).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next iComm
   
   'COMMITTEE_MIN# --- Duplicate Check
   Dim jComm As Integer
   Dim sRole2 As String
   For iComm = Committee.M_1 To Committee.M_3
      For jComm = iComm + 1 To Committee.M_3
         If Trim$(cboCommittee(iComm).Text) = Trim$(cboCommittee(jComm).Text) Then
            sRole = IIf(iComm = Committee.M_1, CONST_COMMITTEE_1_ROLE, CONST_COMMITTEE_ROLE)
            sRole2 = IIf(jComm = Committee.M_1, CONST_COMMITTEE_1_ROLE, CONST_COMMITTEE_ROLE)
         
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อ" & sRole & " และ " & sRole2 & "ประเมินราคาขั้นต่ำซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbAuction.Selected(1) = True
            stbDeal.Selected(1) = True
            If cboCommittee(jComm).Visible And cboCommittee(jComm).enabled Then
               cboCommittee(jComm).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next jComm
   Next iComm
   
   'COMMITTEE_SALES# --- Duplicate Check
   For iComm = Committee.S_1 To Committee.S_3
      For jComm = iComm + 1 To Committee.S_3
         If Trim$(cboCommittee(iComm).Text) = Trim$(cboCommittee(jComm).Text) Then
            sRole = IIf(iComm = Committee.M_1, CONST_COMMITTEE_1_ROLE, CONST_COMMITTEE_ROLE)
            sRole2 = IIf(jComm = Committee.M_1, CONST_COMMITTEE_1_ROLE, CONST_COMMITTEE_ROLE)
         
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อ" & sRole & " และ " & sRole2 & "ขายทอดตลาดซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbAuction.Selected(1) = True
            stbDeal.Selected(1) = True
            If cboCommittee(jComm).Visible And cboCommittee(jComm).enabled Then
               cboCommittee(jComm).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next jComm
   Next iComm
   '---------------------------------------------------------------------------------
   
   If get_optBidType() = "1" Then
      If MskDate(CONST_DATE_AUCTION).Text <> gConstMskDate Then
         If Not Validate_Date(MskDate(CONST_DATE_AUCTION).Text, False, , "วันที่ประมูล", , False) Then
            mLock.UnlockUI
            stbAuction.Selected(2) = True
            If MskDate(CONST_DATE_AUCTION).Visible And MskDate(CONST_DATE_AUCTION).enabled Then
               MskDate(CONST_DATE_AUCTION).SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            If Not Validate_Date_InBudgetYear(MskDate(CONST_DATE_AUCTION).Text, txtBudgerYear.Text) Then
               mLock.UnlockUI
               stbAuction.Selected(2) = True
               If MskDate(CONST_DATE_AUCTION).Visible And MskDate(CONST_DATE_AUCTION).enabled Then
                  MskDate(CONST_DATE_AUCTION).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
      If Not Validate_Time(mskAuctionTime.Text, False, "เวลาประมูล", True) Then
         mLock.UnlockUI
         stbAuction.Selected(2) = True
         If mskAuctionTime.Visible And mskAuctionTime.enabled Then
            mskAuctionTime.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      If MskDate(CONST_DATE_NOTE_APPR).Text <> gConstMskDate Then
         If Not Validate_Date(MskDate(CONST_DATE_NOTE_APPR).Text, False, , "ลงวันที่", , False) Then
            mLock.UnlockUI
            stbDeal.Selected(2) = True
            If MskDate(CONST_DATE_NOTE_APPR).Visible And MskDate(CONST_DATE_NOTE_APPR).enabled Then
               MskDate(CONST_DATE_NOTE_APPR).SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            If Not Validate_Date_InBudgetYear(MskDate(CONST_DATE_NOTE_APPR).Text, txtBudgerYear.Text) Then
               mLock.UnlockUI
               stbDeal.Selected(2) = True
               If MskDate(CONST_DATE_NOTE_APPR).Visible And MskDate(CONST_DATE_NOTE_APPR).enabled Then
                  MskDate(CONST_DATE_NOTE_APPR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If

   For iComm = Committee.M_1 To Committee.S_3
      Call cls.AddCombo(cboCommittee(iComm))
   Next iComm
   Call cls.AddCombo(cboAnnSignName)
   Call cls.AddCombo(cboNoteSignName)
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

Private Function Validate_Time(ByVal pData As String, Optional ByVal isRequire As Boolean, Optional ByVal pCaption As String, Optional ByVal showErrMsg As Boolean = True) As Boolean
   On Error GoTo ErrHandle
   Dim hh As Integer
   Dim mm As Integer
   Dim ss As Integer
   Dim lenData As Integer

   Validate_Time = False
   If Not isRequire Then
      If Trim$(pData) = gConstMskTimeColon Or Trim$(pData) = "" Then
         Validate_Time = True
         GoTo BEFORE_EXIT
      End If
   Else
      If Trim$(pData) = gConstMskTimeColon Or Trim$(pData) = "" Then
         If showErrMsg Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   lenData = Len(pData)
   If lenData = 5 Or lenData = 8 Then
      hh = val(Mid$(pData, 1, 2))
      mm = val(Mid$(pData, 4, 2))
      If lenData = 8 Then
         ss = val(Mid$(pData, 7, 2))
      End If
   Else
      If showErrMsg Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบ" & pCaption, vbNewLine & ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not (hh >= 0 And hh <= 23) Then
      If showErrMsg Then
         Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "ข้อมูลชั่วโมงต้องอยู่ระหว่าง 00 - 23"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not (mm >= 0 And mm <= 59) Then
      If showErrMsg Then
         Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "ข้อมูลนาทีต้องอยู่ระหว่าง 00 - 59"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If lenData = 8 Then
      If Not (ss >= 0 And ss <= 59) Then
         If showErrMsg Then
            Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, vbNewLine & "ข้อมูลวินาทีต้องอยู่ระหว่าง 00 - 59"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   Validate_Time = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Time")
   Err.Raise gErrhandler.LastErrNo, "Validate_Time", gErrhandler.LastErrMsg
End Function

Private Function get_DocStatus() As String
   On Error GoTo ErrHandle

   If chkCancelAll.value = 1 Then
      get_DocStatus = DOC_STATUS_CANCEL_NOTICE
   Else
      get_DocStatus = DOC_STATUS_NOTICE
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "get_DocStatus")
   Err.Raise gErrhandler.LastErrNo, "get_DocStatus", gErrhandler.LastErrMsg
End Function

Private Function get_optBidType() As String
   On Error GoTo ErrHandle
   
   If optBidType(0).value Then get_optBidType = "1"
   If optBidType(1).value Then get_optBidType = "2"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "get_optBidType")
   Err.Raise gErrhandler.LastErrNo, "get_optBidType", gErrhandler.LastErrMsg
End Function

'เรียกใช้ตอนจะ PRINT
Private Sub initOffBefDisposal(ByRef sDataEQBefDisposal As clsEQBefDisposal, ByRef sDataNoteHeader As clsNoteHeader, ByRef sCode As String)
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long, i As Long
   
   Dim sTemp As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim mServiceName As String
   
   Dim iComm As Integer
   Dim iCommOrder As Integer
   Dim sRoleCode As String
   
   mServiceName = "E13_GetOffDisposal"
   
   '---------------- In Case of First Query
   If mDisDocOrgId = "" Then
      mDisDocOrgId = gUser.ORG_ID
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXACTLY_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCESS_OPTION", GET_OFF_EQ_PROCESS_OPT_D06) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mDisDocOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If mOffEqDisID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", mOffEqDisID) Then GoTo BEFORE_EXIT
   ElseIf mOffEqDislNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mOffEqDislNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> OFF_DISPOSAL_ID && DOC_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If

   sDataNoteHeader.OrgName = SASDGetValue(gSaSc, lngSout, "NOTE_ORG_PART") & " " & gUser.Org_Name
   sDataNoteHeader.OrgTel = gUser.Parent_Org_Tel
   sDataNoteHeader.DocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   sDataNoteHeader.DocDate = SASDGetValue(gSaSc, lngSout, "DOC_DATE")
   If sDataNoteHeader.DocDate <> "" Then
      If val(left$(sDataNoteHeader.DocDate, 4)) + 543 > 0 Then
         sDataNoteHeader.DocDate = val(Mid$(sDataNoteHeader.DocDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2))) & " " & val(left$(sDataNoteHeader.DocDate, 4)) + 543
      End If

   End If

   sDataEQBefDisposal.NOTE_APPR_PROC_AMT = SASDGetValue(gSaSc, lngSout, "NOTE_APPR_PROC_AMT")
   '   sDataNoteHeader.Subject = "รายงานการแทงจำหน่ายครุภัณฑ์สำนักงานเสื่อมสภาพ จำนวน " & sDataEQBefDisposal.NOTE_APPR_PROC_AMT & "รายการ (โดยวิธีตกลงราคา)"
   sDataNoteHeader.Subject = SASDGetValue(gSaSc, lngSout, "NOTE_SUBJECT")
   sDataEQBefDisposal.NOTE_INFORM = SASDGetValue(gSaSc, lngSout, "NOTE_INFORM")
   sDataEQBefDisposal.NOTE_APPR_DESC = SASDGetValue(gSaSc, lngSout, "NOTE_APPR_DESC")
   sDataEQBefDisposal.NOTE_APPR_DATE = SASDGetValue(gSaSc, lngSout, "NOTE_APPR_DATE")
   sDataEQBefDisposal.NOTE_APPR_PROC_DESC = SASDGetValue(gSaSc, lngSout, "NOTE_APPR_PROC_DESC")

   If sDataEQBefDisposal.NOTE_APPR_DATE <> "" Then
      If val(left$(sDataEQBefDisposal.NOTE_APPR_DATE, 4)) + 543 > 0 Then
         sDataEQBefDisposal.NOTE_APPR_DATE = val(Mid$(sDataEQBefDisposal.NOTE_APPR_DATE, 9, 2)) & " " & LongMonthTH(val(Mid$(sDataEQBefDisposal.NOTE_APPR_DATE, 6, 2))) & " " & val(left$(sDataEQBefDisposal.NOTE_APPR_DATE, 4)) + 543
      End If
   End If

   sDataEQBefDisposal.NOTE_APPR_PROC_DESC = SASDGetValue(gSaSc, lngSout, "NOTE_APPR_PROC_DESC")
   sDataEQBefDisposal.NOTE_COST_AMT = Format_Number(SASDGetValue(gSaSc, lngSout, "NOTE_COST_AMT"), 2, True)
   sDataEQBefDisposal.NOTE_COST_AMT_TH = modUtil.ConvertBathtoString(val(SASDGetValue(gSaSc, lngSout, "NOTE_COST_AMT")))
   sDataEQBefDisposal.NOTE_BIDDER_NAME = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_NAME")
   If sDataEQBefDisposal.NOTE_BIDDER_NAME = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_NAME = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_NO = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_NO")
   If sDataEQBefDisposal.NOTE_BIDDER_NO = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_NO = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_MOO = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_MOO")
   If sDataEQBefDisposal.NOTE_BIDDER_MOO = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_MOO = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_ROAD = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_ROAD")
   If sDataEQBefDisposal.NOTE_BIDDER_ROAD = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_ROAD = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_TUMBON = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_TUMBON")
   If sDataEQBefDisposal.NOTE_BIDDER_TUMBON = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_TUMBON = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_AMPHUR")
   If sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PROVINCE")
   If sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_PRICE = Format_Number(SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PRICE"), 2, True)
   sDataEQBefDisposal.NOTE_BIDDER_PRICE_TH = modUtil.ConvertBathtoString(val(SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PRICE")))
   If val(SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PRICE")) >= val(SASDGetValue(gSaSc, lngSout, "NOTE_COST_AMT")) Then
      sDataEQBefDisposal.NOTE_COST_DIFF = "สูงกว่าราคาประเมินขั้นต่ำที่ตั้งไว้ " & Format_Number(val(SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PRICE")) - val(SASDGetValue(gSaSc, lngSout, "NOTE_COST_AMT")) & " ", 2, True)
      sDataEQBefDisposal.NOTE_COST_STATE = " บาท (" & sDataEQBefDisposal.NOTE_BIDDER_PRICE & " - " & sDataEQBefDisposal.NOTE_COST_AMT & ") "
   ElseIf val(SASDGetValue(gSaSc, lngSout, "NOTE_COST_AMT")) > val(SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PRICE")) Then
      sDataEQBefDisposal.NOTE_COST_DIFF = "ต่ำกว่าราคาประเมินขั้นต่ำที่ตั้งไว้ " & Format_Number(val(SASDGetValue(gSaSc, lngSout, "NOTE_COST_AMT")) - val(SASDGetValue(gSaSc, lngSout, "NOTE_BIDDER_PRICE")) & " ", 2, True)
      sDataEQBefDisposal.NOTE_COST_STATE = " บาท (" & sDataEQBefDisposal.NOTE_COST_AMT & " - " & sDataEQBefDisposal.NOTE_BIDDER_PRICE & ") "
   End If

   sDataEQBefDisposal.SIGN_NAME = SASDGetValue(gSaSc, lngSout, "NOTE_SIGN_NAME")
   sDataEQBefDisposal.SIGN_POS = SASDGetValue(gSaSc, lngSout, "NOTE_SIGN_POS")

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Sub InitTab()
   On Error GoTo ErrHandle

   stbAuction.AddMenu ("รายละเอียดครุภัณฑ์สำนักงาน")
   stbAuction.AddMenu ("รายชื่อคณะกรรมการ")
   stbAuction.AddMenu ("รายละเอียดประกาศขายทอดตลาด")
   stbAuction.ShowMenu
   
   stbDeal.AddMenu ("รายละเอียดครุภัณฑ์สำนักงาน")
   stbDeal.AddMenu ("รายชื่อคณะกรรมการ")
   stbDeal.AddMenu ("บันทึกข้อความตกลงราคา")
   stbDeal.ShowMenu

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitTab")
   Err.Raise gErrhandler.LastErrNo, "InitTab", gErrhandler.LastErrMsg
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

Public Sub PRINT_Tab_Control_TABDETAIL()
   On Error GoTo ErrHandle

   Dim pcon As Collection
   Dim pHwnd As Collection
   Dim i As Long
   If Not gConColl Is Nothing And Not gConHwnd Is Nothing Then
      Set pcon = New Collection
      Set pHwnd = New Collection
      If (TypeOf stbAuction Is SmartTab) Then
         stbAuction.DrawImage
         For i = 1 To stbAuction.MenuCount
            If Not CheckHaveHwnd(stbAuction.hwnd(i - 1)) Then
               Call pcon.Add(stbAuction)
               Call pHwnd.Add(stbAuction.hwnd(i - 1))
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

Private Function Check_DocStatus() As Boolean
   On Error GoTo ErrHandle

   Check_DocStatus = False

   If mDisDocStatus = PART_DISPOSAL_STATUS_CLOSE Then ' ปิด
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      Call GetResMsg(0, "เอกสารนี้ไม่อยู่ในสถานะแก้ไขข้อมูลได้", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   
   Check_DocStatus = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_DocStatus")
   Err.Raise gErrhandler.LastErrNo, "Check_DocStatus", gErrhandler.LastErrMsg
End Function

Private Sub cboCommittee_Change(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtCommitteePos(Index).Text = cboCommittee(Index).Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtCommitteePos(Index).Text = cboCommittee(Index).Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintNote_Click()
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
   Call initOffBefDisposal(sDataEQBefDisposal, sDataNoteHeader, txtDocNo.tag)
   mReport.C_FORM_NUMBER = "EMSFD06_1"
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintDealRecord_Click")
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

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim ctrl As control
   
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitTab
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   stbDeal.Selected(0) = True
   stbDeal.Visible = False
   
   fraTab1_Grid.Visible = True
   fraTab3_Gov.Visible = False
   fraTab2_Commit.Visible = False
   fraTab4_Doc.Visible = False
   
   fraTab1_Grid.BackColor = COLOR_TAB_PANEL
   fraTab3_Gov.BackColor = COLOR_TAB_PANEL
   fraTab2_Commit.BackColor = COLOR_TAB_PANEL
   fraTab4_Doc.BackColor = COLOR_TAB_PANEL
   
   Frame2.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL
   Frame5.BackColor = COLOR_TAB_PANEL
   Frame6.BackColor = COLOR_TAB_PANEL
   
   chkCancelAnnFlagD.BackColor = COLOR_TAB_PANEL
   
   cmdDate(CONST_DATE_DOC).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONST_DATE_AUCTION).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONST_DATE_NOTE_APPR).Picture = LoadResPicture("CALENDAR", 0)
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   For Each ctrl In Me.Controls
      If TypeOf ctrl Is ComboSelect Then
         ctrl.Clone = gCboOfficer
         ctrl.LockLevel = cbsOffice
      End If
   Next
   
   Call ShowAuctionTab
   
   If Not modCombo.LoadDataCboProvince(cboNoteBidderProvince, mCboProvince(), True) Then GoTo BEFORE_EXIT
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSSD06 Is Nothing Then Set frmEMSSD06 = Nothing
   
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cboAnnSignName_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtAnnPosition.Text = cboAnnSignName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAnnSignName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAnnSignName_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtAnnPosition.Text = cboAnnSignName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAnnSignName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboNoteSignName_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtNoteSignPos.Text = cboNoteSignName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboNoteSignName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboNoteSignName_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtNoteSignPos.Text = cboNoteSignName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboNoteSignName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCancelAll_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkCancelAll.value = 1 Then
      txtCancelAllReason.enabled = True
   Else
      txtCancelAllReason.enabled = False
      txtCancelAllReason.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkCancelAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCancelAnnFlagD_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Me.chkCancelAnnFlagD.value = 1 Then
      Me.txtCancelAnnReason.Locked = False
   Else
      Me.txtCancelAnnReason.Locked = True
      txtCancelAnnReason.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkCancelAnnFlagD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub clear_optBidType()
   optBidType(0).value = False
   optBidType(1).value = False
End Sub

Private Sub cmdAddDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim iLastIndex As Integer
   iLastIndex = mCArray.ItemCount

   dMode = Add
   Call SetDetailMode(dMode)

   Call ShowPopUpJN5_ForDisposal
   
   grdData.Row = iLastIndex + 1

   dMode = Ready
   Call SetDetailMode(dMode)
   Call FillDetail
   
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

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearScreen(True, True)
   Call ClearDetail
   Call ClearGrid

   iMode = Add
   dMode = Ready
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtBudgerYear.Visible And txtBudgerYear.enabled Then
      txtBudgerYear.SetFocus
   End If

   optBidType.Item(0).value = True
   Call ShowAuctionTab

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

   Dim blnEdit As Boolean

   If iMode = Add Then
      iMode = Initial
      dMode = Initial
      
      Call ClearScreen(True, True)
      Call ClearDetail
      Call ClearGrid
   ElseIf iMode = Edit Then
      iMode = Ready
      dMode = Initial
      
      Call ClearScreen(False, True)
      
      txtDocNo.Text = mOffEqDislNo
      If Not LoadData() Then GoTo BEFORE_EXIT
      Call FillDetail
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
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

Private Sub cmdDeleteDetail_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim iRow As Long
   'Just in Case
   'ปกติลบรายการในโหมด ADD ไม่ได้อยู่แล้ว
   If dMode = Add Then GoTo BEFORE_EXIT

   '************** Mode Delete **********
   If grdData.Row > 0 Then
      If mCArray.ItemCount > 0 Then
         iRow = grdData.RowIndex(grdData.Row)
         
         If MsgBox(GetMsg(Delete_Data_Confirm, "ครุภัณฑ์สำนักงาน " & txtOffEqNo.Text & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         
         mCArray.Remove iRow
         
         Call ReorderSeq
         
         mCGridEx.Rebind
         If grdData.ItemCount <> 0 Then
            grdData.Row = iRow
         End If

         dMode = Ready
         Call SetDetailMode(dMode)
         Call FillDetail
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

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True, True)
   Call ClearGrid
   Call ClearDetail
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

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

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)
   
   If dMode <> Ready Then GoTo BEFORE_EXIT
   
   If Not UpdateDetailData Then GoTo BEFORE_EXIT
   
   grdData.Row = iRow
   Call mCGridEx.RefreshRowIndex(iRow)
   Call FillDetail
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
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

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not IsDocEditable Then
      Call GetResMsg(0, "เลขที่ประกาศนี้ มีผลการขายทอดตลาดแล้ว ไม่สามารถแก้ไขได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   iMode = Edit
   dMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call FillDetail
   
   mOffEqDislNo = Trim$(txtDocNo.Text)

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

Private Sub cmdFindOrg_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpDocNo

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

Private Sub cmdPrintMin_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim ErrCode As Long
   If Not PrintReport(ErrCode, "EMSFD06") Then GoTo BEFORE_EXIT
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
   Dim mReport As ClsRptEMSFD06_1
   Set mReport = New ClsRptEMSFD06_1
   
   Set sDataPayOut = New clsPayOut
   
   Call initEQPayOut(sDataPayOut, txtDocNo.tag)
   
   mReport.C_FORM_NUMBER = "EMSFD06_1"
   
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

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long, i As Long
   
   Dim sTemp As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim mServiceName As String
   
   Dim iComm As Integer
   Dim iCommOrder As Integer
   Dim sRoleCode As String
   Dim sMskDate As String
   
   mServiceName = "E13_GetOffDisposal"
   
   '---------------- In Case of First Query
   If mDisDocOrgId = "" Then
      mDisDocOrgId = gUser.ORG_ID
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXACTLY_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCESS_OPTION", GET_OFF_EQ_PROCESS_OPT_D06) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mDisDocOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If mOffEqDisID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", mOffEqDisID) Then GoTo BEFORE_EXIT
   ElseIf mOffEqDislNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mOffEqDislNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> OFF_DISPOSAL_ID && DOC_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If

   sDataNoteHeader.Inform = "เรื่อง " & SASDGetValue(gSaSc, lngSout, "ANN_SUBJECT")
   sDataNoteHeader.DocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   sDataNoteHeader.DocDate = SASDGetValue(gSaSc, lngSout, "DOC_DATE")
   sMskDate = sDataNoteHeader.DocDate
   If sMskDate <> "" Then
      If val(left$(sDataNoteHeader.DocDate, 4)) + 543 > 0 Then
         sDataNoteHeader.DocDay = val(Mid$(sDataNoteHeader.DocDate, 9, 2))
         sDataNoteHeader.DocMonth = LongMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2)))
         sDataNoteHeader.DocYear = val(left$(sDataNoteHeader.DocDate, 4)) + 543
         sDataNoteHeader.DocDate = val(Mid$(sDataNoteHeader.DocDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2))) & " " & val(left$(sDataNoteHeader.DocDate, 4)) + 543
      End If
   End If
   
   sDataNoteHeader.SellObject = SASDGetValue(gSaSc, lngSout, "ANN_WISH")
   sDataNoteHeader.Amt = Format_Number(SASDGetValue(gSaSc, lngSout, "ANN_ERN_AMT"), 2, True) & ".-"
   sDataNoteHeader.AmtTh = modUtil.ConvertBathtoString(val(SASDGetValue(gSaSc, lngSout, "ANN_ERN_AMT")))
   sDataNoteHeader.OrgName = SASDGetValue(gSaSc, lngSout, "ANN_SHOW_PLACE")
   sDataNoteHeader.InGovTimeBy = SASDGetValue(gSaSc, lngSout, "ANN_SHOW_PLACE_BY")
   sDataNoteHeader.BidDate = SASDGetValue(gSaSc, lngSout, "ANN_AUCTION_DATETIME")
   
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

   sDataNoteHeader.BidPlace = SASDGetValue(gSaSc, lngSout, "ANN_AUCTION_PLACE")
   sDataNoteHeader.SIGN_NAME = SASDGetValue(gSaSc, lngSout, "ANN_SIGN_NAME")
   sDataNoteHeader.SIGN_POS = SASDGetValue(gSaSc, lngSout, "ANN_SIGN_POS")
   sDataNoteHeader.ANN_REMARK = SASDGetValue(gSaSc, lngSout, "ANN_REMARK")

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim ErrCode As Long
   If Not PrintReport(ErrCode, "EMSFD06-1") Then GoTo BEFORE_EXIT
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

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim ErrCode As Long
   
   If Not Check_DocStatus() Then GoTo BEFORE_EXIT
   If Not Validate_Master Then GoTo BEFORE_EXIT
   
   mOffEqDislNo = Trim$(txtDocNo.Text)
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   Else
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If

   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call ClearGrid
   
   If Not LoadData() Then GoTo BEFORE_EXIT

   Call FillDetail
   
   mLock.UnlockUI
   stbAuction.Selected(0) = True
   stbDeal.Selected(0) = True
   
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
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

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpDocNo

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

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If dMode = Add Then GoTo BEFORE_EXIT
   
   Call FillDetail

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

Private Sub mskAuctionTime_GotFocus()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskAuctionTime)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskAuctionTime_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub optBidType_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call DecodeBidType(Index + 1)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optBidType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbAuction_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.fraTab1_Grid.Visible = False
   Me.fraTab2_Commit.Visible = False
   Me.fraTab3_Gov.Visible = False
   Me.fraTab4_Doc.Visible = False
      
   Select Case Index
      Case 0
         Me.fraTab1_Grid.Visible = True
         Me.fraTab1_Grid.enabled = True
      Case 1
         Me.fraTab2_Commit.Visible = True
         Me.fraTab2_Commit.enabled = True
      Case 2
         Me.fraTab4_Doc.Visible = True
         Me.fraTab4_Doc.enabled = True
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

Private Sub stbDeal_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.fraTab1_Grid.Visible = False
   Me.fraTab2_Commit.Visible = False
   Me.fraTab3_Gov.Visible = False
   Me.fraTab4_Doc.Visible = False

   Select Case Index
      Case 0
         Me.fraTab1_Grid.Visible = True
         Me.fraTab1_Grid.enabled = True
      Case 1
         Me.fraTab2_Commit.Visible = True
         Me.fraTab2_Commit.enabled = True
      Case 2
         Me.fraTab3_Gov.Visible = True
         Me.fraTab3_Gov.enabled = True
         
         Me.mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         Me.txtOrgName.Text = gUser.Org_Name
         Me.txtTelNumber.Text = gUser.Parent_Org_Tel
         Me.mskOrgCode.enabled = False
         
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

Private Sub txtDocNo_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True)
   Call ClearGrid
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If iMode = Initial Then
      mOffEqDislNo = Trim$(txtDocNo.Text)
      mDisDocOrgId = gUser.ORG_ID
   End If
   
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   
   If Not LoadData() Then GoTo BEFORE_EXIT
   Call FillDetail

   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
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

