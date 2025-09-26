VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0357D97A-FA53-484E-8B28-3B1BDAD37129}#5.2#0"; "SMTISC5.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS101 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7650
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7650
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   84
      Top             =   -90
      Width           =   11715
      Begin VB.CommandButton cmdRent 
         Caption         =   "..."
         Height          =   300
         Left            =   8475
         Style           =   1  'Graphical
         TabIndex        =   162
         TabStop         =   0   'False
         Top             =   2700
         Width           =   375
      End
      Begin VB.CommandButton cmdNext 
         Caption         =   ">"
         Height          =   315
         Left            =   5820
         TabIndex        =   9
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdPrevious 
         Caption         =   "<"
         Height          =   315
         Left            =   4680
         TabIndex        =   6
         Top             =   540
         Width           =   255
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   5
         Left            =   5805
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   900
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   4
         Left            =   5835
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin VB.Frame fraMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FFFFFF&
         Height          =   1695
         Left            =   240
         TabIndex        =   110
         Top             =   4470
         Width           =   11055
         Begin VB.Frame fraCreateName 
            BackColor       =   &H00C0FFC0&
            BorderStyle     =   0  'None
            Height          =   1395
            Left            =   840
            TabIndex        =   154
            Top             =   240
            Visible         =   0   'False
            Width           =   11505
            Begin VB.CommandButton cmdPrintEqCon 
               Caption         =   "พิมพ์รายงานเครื่องจักรกลตามสัญญา"
               Height          =   375
               Left            =   8430
               TabIndex        =   159
               Top             =   1020
               Width           =   2805
            End
            Begin EMS.ComboSelect cboCreateName 
               Height          =   315
               Left            =   2235
               TabIndex        =   72
               Top             =   150
               Width           =   3135
               _ExtentX        =   5530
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
               RoleName        =   "เจ้าหน้าที่พัสดุ"
            End
            Begin EMS.SmartTextBox txtCreatePos 
               Height          =   315
               Left            =   2235
               TabIndex        =   73
               TabStop         =   0   'False
               Top             =   495
               Width           =   3135
               _ExtentX        =   5530
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.ComboSelect cboVerifyName 
               Height          =   315
               Left            =   6720
               TabIndex        =   74
               Top             =   150
               Width           =   3135
               _ExtentX        =   5530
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
               RoleName        =   "เจ้าหน้าที่พัสดุ"
            End
            Begin EMS.SmartTextBox txtVeriFyPos 
               Height          =   315
               Left            =   6720
               TabIndex        =   75
               TabStop         =   0   'False
               Top             =   495
               Width           =   3135
               _ExtentX        =   5530
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label56 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1620
               TabIndex        =   158
               Top             =   525
               Width           =   600
            End
            Begin VB.Label Label55 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้กำหนดหมายเลขรหัสกรม"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   375
               TabIndex        =   157
               Top             =   180
               Width           =   1845
            End
            Begin VB.Label Label53 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   4
               Left            =   6030
               TabIndex        =   156
               Top             =   525
               Width           =   600
            End
            Begin VB.Label Label53 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ตรวจสอบ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   3
               Left            =   5865
               TabIndex        =   155
               Top             =   180
               Width           =   765
            End
         End
         Begin VB.Frame fraAdd_Cus 
            BorderStyle     =   0  'None
            Height          =   1455
            Left            =   5310
            TabIndex        =   111
            Top             =   300
            Visible         =   0   'False
            Width           =   11415
            Begin EMS.SmartTextBox txtVendor_name 
               Height          =   315
               Left            =   1620
               TabIndex        =   60
               Top             =   60
               Width           =   8160
               _ExtentX        =   14393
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
            Begin EMS.SmartTextBox txtDealer_name 
               Height          =   315
               Left            =   1620
               TabIndex        =   62
               Top             =   780
               Width           =   8160
               _ExtentX        =   14393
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
            Begin EMS.SmartTextBox txtVendor_Add 
               Height          =   315
               Left            =   1620
               TabIndex        =   61
               Top             =   420
               Width           =   8160
               _ExtentX        =   14393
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
            Begin EMS.SmartTextBox txtDealer_Add 
               Height          =   315
               Left            =   1620
               TabIndex        =   63
               Top             =   1140
               Width           =   8160
               _ExtentX        =   14393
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
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ชื่อผู้ขาย/ผู้บริจาค"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   360
               TabIndex        =   115
               Top             =   90
               Width           =   1215
            End
            Begin VB.Label Label21 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ที่อยู่ผู้ขาย/ผู้บริจาค"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   255
               TabIndex        =   114
               Top             =   435
               Width           =   1320
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ที่อยู่ตัวแทนจำหน่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   165
               TabIndex        =   113
               Top             =   1170
               Width           =   1410
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ชื่อตัวแทนจำหน่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   270
               TabIndex        =   112
               Top             =   810
               Width           =   1305
            End
         End
         Begin VB.Frame fraService 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Caption         =   "/"
            Height          =   1500
            Left            =   570
            TabIndex        =   146
            Top             =   30
            Visible         =   0   'False
            Width           =   9975
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   7
               Left            =   5340
               Style           =   1  'Graphical
               TabIndex        =   56
               TabStop         =   0   'False
               Top             =   45
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   6
               Left            =   3330
               Style           =   1  'Graphical
               TabIndex        =   54
               TabStop         =   0   'False
               Top             =   45
               Width           =   375
            End
            Begin EMS.SmartTextBox txtAfterServiceRemark 
               Height          =   495
               Left            =   2205
               TabIndex        =   58
               Top             =   405
               Width           =   7845
               _ExtentX        =   13838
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   6
               Left            =   2190
               TabIndex        =   53
               Top             =   45
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   7
               Left            =   4200
               TabIndex        =   55
               Top             =   45
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtWarrantyMeter 
               Height          =   315
               Left            =   7875
               TabIndex        =   57
               Top             =   45
               Width           =   1110
               _ExtentX        =   1958
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   7
               MaxValue        =   999999999
               MaxLength       =   9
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
            Begin EMS.SmartTextBox txtWarrentyRemark 
               Height          =   495
               Left            =   2205
               TabIndex        =   59
               Top             =   945
               Width           =   7845
               _ExtentX        =   13838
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
            Begin VB.Label Label50 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3825
               TabIndex        =   151
               Top             =   75
               Width           =   180
            End
            Begin VB.Label Label51 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ระยะเวลาบริการหล่อลื่น"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   510
               TabIndex        =   150
               Top             =   75
               Width           =   1635
            End
            Begin VB.Label Label53 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "มิเตอร์หมดบริการหล่อลื่น"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   6075
               TabIndex        =   149
               Top             =   75
               Width           =   1740
            End
            Begin VB.Label Label53 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "บริการหลังการขาย"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   870
               TabIndex        =   148
               Top             =   405
               Width           =   1275
            End
            Begin VB.Label Label53 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ประกันความเสียหาย"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   2
               Left            =   720
               TabIndex        =   147
               Top             =   945
               Width           =   1425
            End
         End
         Begin VB.Frame fraDetail_Car 
            BackColor       =   &H00C0C0FF&
            BorderStyle     =   0  'None
            Height          =   1380
            Left            =   810
            TabIndex        =   116
            Top             =   1020
            Width           =   11415
            Begin EMS.SmartTextBox txtCapacity 
               Height          =   315
               Left            =   2160
               TabIndex        =   67
               Top             =   480
               Width           =   4605
               _ExtentX        =   8123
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
            Begin EMS.SmartTextBox txtCar_Weigth 
               Height          =   315
               Left            =   8220
               TabIndex        =   69
               Top             =   75
               Width           =   1665
               _ExtentX        =   2937
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   1000000000
               MaxLength       =   14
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
            Begin EMS.SmartTextBox txtCar_w1 
               Height          =   315
               Left            =   8220
               TabIndex        =   70
               Top             =   480
               Width           =   1665
               _ExtentX        =   2937
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   1000000000
               MaxLength       =   14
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
            Begin EMS.SmartTextBox txtCar_Weigth_Sum 
               Height          =   315
               Left            =   8220
               TabIndex        =   71
               Top             =   855
               Width           =   1665
               _ExtentX        =   2937
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   1000000000
               MaxLength       =   14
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
            Begin EMS.SmartTextBox txtCar_Size 
               Height          =   315
               Index           =   1
               Left            =   3810
               TabIndex        =   65
               Top             =   75
               Width           =   1245
               _ExtentX        =   2196
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtCar_Size 
               Height          =   315
               Index           =   2
               Left            =   5520
               TabIndex        =   66
               Top             =   75
               Width           =   1245
               _ExtentX        =   2196
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtCar_Size 
               Height          =   315
               Index           =   0
               Left            =   2160
               TabIndex        =   64
               Top             =   75
               Width           =   1245
               _ExtentX        =   2196
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtCar_Detail 
               Height          =   645
               Left            =   2160
               TabIndex        =   68
               Top             =   855
               Width           =   4605
               _ExtentX        =   8123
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
            Begin VB.Label Label54 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ขนาดสมรรถนะ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1065
               TabIndex        =   153
               Top             =   495
               Width           =   1065
            End
            Begin VB.Label lblcar 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "อุปกรณ์ประจำรถ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   960
               TabIndex        =   145
               Top             =   855
               Width           =   1155
            End
            Begin VB.Label Label26 
               Alignment       =   2  'Center
               BackColor       =   &H00E8EFE0&
               Caption         =   "X"
               Height          =   255
               Left            =   5175
               TabIndex        =   127
               Top             =   120
               Width           =   195
            End
            Begin VB.Label Label22 
               Alignment       =   2  'Center
               BackColor       =   &H00E8EFE0&
               Caption         =   "X"
               Height          =   255
               Left            =   3495
               TabIndex        =   126
               Top             =   120
               Width           =   195
            End
            Begin VB.Label Label39 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "กิโลกรัม"
               Height          =   195
               Left            =   9930
               TabIndex        =   123
               Top             =   900
               Width           =   570
            End
            Begin VB.Label Label40 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "กิโลกรัม"
               Height          =   195
               Left            =   9930
               TabIndex        =   122
               Top             =   480
               Width           =   570
            End
            Begin VB.Label Label41 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "กิโลกรัม"
               Height          =   195
               Left            =   9930
               TabIndex        =   121
               Top             =   75
               Width           =   570
            End
            Begin VB.Label Label42 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "น้ำหนักรวม"
               Height          =   195
               Left            =   7365
               TabIndex        =   120
               Top             =   855
               Width           =   810
            End
            Begin VB.Label Label43 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "น้ำหนักบรรทุก"
               Height          =   195
               Left            =   7155
               TabIndex        =   119
               Top             =   495
               Width           =   1020
            End
            Begin VB.Label Label44 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "ขนาดตัวเครื่องจักรกล (กxยxส)"
               Height          =   255
               Left            =   15
               TabIndex        =   118
               Top             =   75
               Width           =   2115
            End
            Begin VB.Label Label45 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "น้ำหนักรถ"
               Height          =   255
               Left            =   7380
               TabIndex        =   117
               Top             =   75
               Width           =   795
            End
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   120
         TabIndex        =   129
         Top             =   6300
         Width           =   11355
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   130
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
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
            Left            =   3480
            TabIndex        =   131
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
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
            Left            =   6420
            TabIndex        =   132
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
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
            Left            =   9600
            TabIndex        =   133
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   137
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   136
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   135
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   134
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdCon_no 
         Caption         =   "..."
         Height          =   300
         Left            =   3720
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   2055
         TabIndex        =   4
         Top             =   540
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdModel_id 
         Caption         =   "..."
         Height          =   300
         Left            =   8475
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1620
         Width           =   375
      End
      Begin VB.ComboBox cboTax_Date 
         Height          =   315
         ItemData        =   "frmEMSS101.frx":0000
         Left            =   2055
         List            =   "frmEMSS101.frx":0002
         TabIndex        =   17
         Text            =   "cboTax_Date"
         Top             =   2340
         Width           =   1815
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   5445
         Style           =   1  'Graphical
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   3060
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   3195
         Style           =   1  'Graphical
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   2700
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   3195
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   3060
         Width           =   375
      End
      Begin VB.CommandButton cmdPicture 
         Caption         =   "เพิ่ม/แก้ไข ภาพถ่าย"
         Height          =   315
         Left            =   9890
         TabIndex        =   51
         Top             =   3780
         Width           =   1695
      End
      Begin VB.ComboBox cboType_oil 
         Height          =   315
         ItemData        =   "frmEMSS101.frx":0004
         Left            =   7695
         List            =   "frmEMSS101.frx":0006
         TabIndex        =   35
         Text            =   "cboType_oil"
         Top             =   900
         Width           =   1155
      End
      Begin VB.CommandButton cmdMake_id 
         Caption         =   "..."
         Height          =   300
         Left            =   8475
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   1260
         Width           =   375
      End
      Begin VB.CommandButton cmdCap_id 
         Caption         =   "..."
         Height          =   300
         Left            =   8475
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   540
         Width           =   375
      End
      Begin VB.CommandButton cmdEng_id 
         Caption         =   "..."
         Height          =   300
         Left            =   8475
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin VB.CommandButton cmdEng_Make 
         Caption         =   "..."
         Height          =   300
         Left            =   8475
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   1980
         Width           =   375
      End
      Begin VB.ComboBox cboType_Money 
         Height          =   315
         ItemData        =   "frmEMSS101.frx":0008
         Left            =   2055
         List            =   "frmEMSS101.frx":000A
         TabIndex        =   13
         Text            =   "cboType_Money"
         Top             =   1260
         Width           =   4140
      End
      Begin VB.ComboBox cboOk 
         Height          =   315
         ItemData        =   "frmEMSS101.frx":000C
         Left            =   2055
         List            =   "frmEMSS101.frx":000E
         TabIndex        =   14
         Text            =   "cboOk"
         Top             =   1620
         Width           =   4140
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3180
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   540
         Width           =   375
      End
      Begin EMS.SmartTextBox txtEng_Cost 
         Height          =   315
         Left            =   7680
         TabIndex        =   49
         Top             =   3420
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   3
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
      Begin EMS.SmartTextBox txtYear_Product 
         Height          =   315
         Left            =   2055
         TabIndex        =   26
         Top             =   3780
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   2600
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
      Begin EMS.SmartTextBox txtOld 
         Height          =   315
         Left            =   5250
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1980
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtOld_Doh 
         Height          =   315
         Left            =   2055
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1980
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtReceipt 
         Height          =   315
         Left            =   2055
         TabIndex        =   10
         Top             =   900
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtEng_id 
         Height          =   315
         Left            =   7695
         TabIndex        =   29
         Top             =   180
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtEng_name 
         Height          =   315
         Left            =   8880
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   180
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtCap_id 
         Height          =   315
         Left            =   7695
         TabIndex        =   32
         Top             =   540
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   1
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
      Begin EMS.SmartTextBox txtMake_id 
         Height          =   315
         Left            =   7695
         TabIndex        =   37
         Top             =   1260
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtMake_name 
         Height          =   315
         Left            =   8880
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   1260
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtModel_name 
         Height          =   315
         Left            =   8880
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   1620
         Width           =   2685
         _ExtentX        =   4736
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
      Begin EMS.SmartTextBox txtMakeMotor_id 
         Height          =   315
         Left            =   7695
         TabIndex        =   43
         Top             =   1980
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtMakeMotor_name 
         Height          =   315
         Left            =   8880
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   1980
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtType_oil_name 
         Height          =   315
         Left            =   8880
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   900
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtcountry 
         Height          =   315
         Left            =   2055
         TabIndex        =   25
         Top             =   3420
         Width           =   4110
         _ExtentX        =   7250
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
      Begin EMS.SmartTextBox txtEng_Count 
         Height          =   315
         Left            =   7695
         TabIndex        =   47
         Top             =   3060
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtModel_id 
         Height          =   315
         Left            =   7695
         TabIndex        =   40
         Top             =   1620
         Width           =   735
         _ExtentX        =   1296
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   2055
         TabIndex        =   18
         Top             =   2700
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   2055
         TabIndex        =   21
         Top             =   3060
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   3
         Left            =   4305
         TabIndex        =   23
         Top             =   3060
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtColor 
         Height          =   315
         Left            =   3960
         TabIndex        =   27
         Top             =   3780
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   30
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
      Begin EMS.SmartTextBox txtCon_no 
         Height          =   315
         Left            =   2055
         TabIndex        =   0
         Top             =   180
         Width           =   1635
         _ExtentX        =   2884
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
      Begin EMS.SmartTextBox txtMeter 
         Height          =   315
         Left            =   5265
         TabIndex        =   20
         Top             =   2700
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   7
         MaxValue        =   999999999
         MaxLength       =   9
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
      Begin EMS.SmartTextBox txtREC_QTY 
         Height          =   315
         Left            =   10260
         TabIndex        =   48
         Top             =   3060
         Visible         =   0   'False
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   1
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
      Begin SMTISC5.SmarTISc SmartTisC 
         Height          =   375
         Left            =   11070
         TabIndex        =   140
         Top             =   4230
         Visible         =   0   'False
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   661
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   4
         Left            =   4725
         TabIndex        =   2
         Top             =   180
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   5
         Left            =   4695
         TabIndex        =   11
         Top             =   900
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRecieptOrder 
         Height          =   315
         Left            =   4950
         TabIndex        =   7
         Top             =   540
         Width           =   345
         _ExtentX        =   609
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   99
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
      Begin EMS.SmartTextBox txtHorsePower 
         Height          =   315
         Left            =   5280
         TabIndex        =   28
         Top             =   3780
         Width           =   880
         _ExtentX        =   1561
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   3
         MaxValue        =   999999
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
      Begin EMS.SmartTextBox txtTotalOrder 
         Height          =   315
         Left            =   5460
         TabIndex        =   8
         Top             =   540
         Width           =   345
         _ExtentX        =   609
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtCap_name 
         Height          =   315
         Left            =   8880
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   540
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   330
         Left            =   90
         TabIndex        =   52
         Top             =   4185
         Width           =   3390
         _ExtentX        =   5980
         _ExtentY        =   582
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin EMS.SmartTextBox txtContractCost 
         Height          =   315
         Left            =   7680
         TabIndex        =   50
         Top             =   3780
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   3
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
      Begin EMS.SmartTextBox txtRent_name 
         Height          =   315
         Left            =   8880
         TabIndex        =   163
         TabStop         =   0   'False
         Top             =   2700
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtRent_id 
         Height          =   315
         Left            =   7695
         TabIndex        =   164
         Top             =   2700
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtModel_Motor 
         Height          =   315
         Left            =   7695
         TabIndex        =   46
         Top             =   2340
         Width           =   3885
         _ExtentX        =   6853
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
      Begin VB.Label lblRentGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6390
         TabIndex        =   165
         Top             =   2700
         Width           =   1215
      End
      Begin VB.Label Label57 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   255
         Left            =   9195
         TabIndex        =   161
         Top             =   3780
         Width           =   675
      End
      Begin VB.Label lblContractCost 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ราคารวม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6990
         TabIndex        =   160
         Top             =   3780
         Width           =   630
      End
      Begin VB.Label Label52 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "/"
         Height          =   195
         Left            =   5340
         TabIndex        =   152
         Top             =   570
         Width           =   75
      End
      Begin VB.Label Label47 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "แรงม้า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4800
         TabIndex        =   144
         Top             =   3780
         Width           =   465
      End
      Begin VB.Label Label46 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่ตรวจรับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3705
         TabIndex        =   143
         Top             =   570
         Width           =   945
      End
      Begin VB.Label Label37 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4065
         TabIndex        =   142
         Top             =   960
         Width           =   570
      End
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   4095
         TabIndex        =   141
         Top             =   210
         Width           =   570
      End
      Begin VB.Label lblREC_QTY2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เครื่อง/คัน"
         Height          =   255
         Left            =   10920
         TabIndex        =   138
         Top             =   3060
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label32 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "มิเตอร์หมดประกัน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3900
         TabIndex        =   128
         Top             =   2700
         Width           =   1335
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สัญญา/หนังสืออนุมัติเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   240
         TabIndex        =   125
         Top             =   210
         Width           =   1770
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สีเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2880
         TabIndex        =   124
         Top             =   3780
         Width           =   1005
      End
      Begin VB.Label Label18 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เครื่อง/คัน"
         Height          =   255
         Left            =   8655
         TabIndex        =   109
         Top             =   3060
         Width           =   735
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเทศที่ผลิต"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1050
         TabIndex        =   108
         Top             =   3420
         Width           =   975
      End
      Begin VB.Label Label30 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวดภาษี"
         Height          =   195
         Left            =   1455
         TabIndex        =   107
         Top             =   2370
         Width           =   570
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7125
         TabIndex        =   106
         Top             =   3060
         Width           =   495
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระยะรับประกัน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   990
         TabIndex        =   105
         Top             =   3060
         Width           =   1035
      End
      Begin VB.Label Label12 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3930
         TabIndex        =   104
         Top             =   3060
         Width           =   255
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันจดทะเบียน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1035
         TabIndex        =   103
         Top             =   2700
         Width           =   990
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยี่ห้อเครื่องยนต์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6555
         TabIndex        =   102
         Top             =   2010
         Width           =   1065
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสต้นกำลัง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6765
         TabIndex        =   101
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสสมรรถนะ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6660
         TabIndex        =   100
         Top             =   570
         Width           =   960
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่นเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6495
         TabIndex        =   98
         Top             =   1650
         Width           =   1125
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยี่ห้อเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6405
         TabIndex        =   97
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6420
         TabIndex        =   96
         Top             =   210
         Width           =   1200
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วิธีการได้มา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1200
         TabIndex        =   95
         Top             =   1680
         Width           =   825
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1200
         TabIndex        =   94
         Top             =   1290
         Width           =   825
      End
      Begin VB.Label Label36 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่คณะกรรมการตรวจรับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   165
         TabIndex        =   93
         Top             =   570
         Width           =   1860
      End
      Begin VB.Label Label35 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี"
         Height          =   255
         Left            =   6240
         TabIndex        =   92
         Top             =   2010
         Width           =   195
      End
      Begin VB.Label Label34 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี"
         Height          =   255
         Left            =   3030
         TabIndex        =   91
         Top             =   2010
         Width           =   195
      End
      Begin VB.Label Label33 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท/คัน"
         Height          =   255
         Left            =   9195
         TabIndex        =   90
         Top             =   3420
         Width           =   675
      End
      Begin VB.Label Label31 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบเบิกเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1185
         TabIndex        =   89
         Top             =   960
         Width           =   840
      End
      Begin VB.Label Label28 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อายุการใช้งานกรมบัญชีกลาง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3210
         TabIndex        =   88
         Top             =   2010
         Width           =   1995
      End
      Begin VB.Label Label27 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อายุการใช้งานกรมทางหลวง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   90
         TabIndex        =   87
         Top             =   2010
         Width           =   1920
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ราคาเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6360
         TabIndex        =   86
         Top             =   3420
         Width           =   1260
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ.ที่ผลิต"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1155
         TabIndex        =   85
         Top             =   3780
         Width           =   870
      End
      Begin VB.Label lblREC_QTY 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกแล้ว"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9495
         TabIndex        =   139
         Top             =   3060
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่นเครื่องยนต์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6645
         TabIndex        =   99
         Top             =   2340
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5700
      TabIndex        =   80
      Top             =   7200
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   79
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   82
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   81
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   78
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   77
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   76
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   83
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS101"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS101"
Private Const SCREEN_ID As String = "EMSS101"
Private Const TITLE_NAME As String = "การบันทึกสัญญา / หนังสืออนุมัติรับบริจาค"
Private mSCREEN_NO As String
Private Const mCONST_RECEIPT_DATE As Long = 0
Private Const mCONST_LICENSE_DATE As Long = 1
Private Const mCONST_WARRANTY_EFF_DATE As Long = 2
Private Const mCONST_WARRANTY_EXP_DATE As Long = 3
Private Const mCONST_DOC_DATE As Long = 4
Private Const mCONST_REQUEST_DATE As Long = 5
Private Const mCONST_LUB_WARRANTY_EFF_DATE As Long = 6
Private Const mCONST_LUB_WARRANTY_EXP_DATE As Long = 7

'ข้อมูล showdata all
Private mAcboTypeOld_name() As String
Private mAcboTypeMoney() As String
Private mAcboOk() As String
Private msEng_id As String
Private msNum_id As String
Private msDate As String
Private msType As String
Private msEng_Count As String
Private msForm As String
Public gsButton_Mode As String ' สำหรับ Setbutton ภาพถ่ายเครื่องจักร
Private iMode As Enum_ScrMode
Private mEQ_CON_ID As String
Private mF1281_D_ID As String
Private mOUT_EQ_COUNT   'ตรวจสอบว่ามีการคำนวณค่าเสือมไปแล้ว
Private mREC_QTY 'จำนวนเครื่องจักรที่บันทึกไปแล้ว
Private BUDGET_EQUIP_TYPE As String
Private Org_ID As String
Private org_center As String
Private mCheckCon_no As String
Private mClsReport As clsReport
Private mEQ_MONEY_TYPE_CODE_OLD As String
Private mREF_TYPE_CODE_OLD As String
Private mEQ_MONEY_TYPE_NAME_OLD As String
Private mREF_TYPE_NAME_OLD As String

Private mEQ_TYPE_CODE_OLD As String
Private mEQ_TYPE_NAME_OLD As String
Private mEQ_CAP_CODE_OLD As String
Private mEQ_CAP_NAME_OLD As String
Private mEQ_MAKE_CODE_OLD As String
Private mEQ_MAKE_NAME_OLD As String
Private mEQ_MODEL_CODE_OLD As String
Private mEQ_MODEL_NAME_OLD As String
Private mEN_MAKE_CODE_OLD As String
Private mEN_MAKE_NAME_OLD As String
Private mEN_TYPE_CODE As String
Private mEN_TYPE_NAME As String

Private mIMAGE_ID As String
Private mIMAGE_TYPE As String
Private mIMAGE_ID_OLD As String
Private mIMAGE_TYPE_OLD As String
Private mIMAGE_POSITION As String
Private EQ_INDEX As Long
Private EQ_COUNT As Long
Private Type myData_
   conId As String
   conNo As String
   partReqNo As String
   partReqDate As String
   receiptDate As String
   budgetEqType As String
   eqMoneyTypeCode As String
   refTypeCode As String
   ecoLifeMof As String
   ecoLifeDoh As String
   ecoLifeIn As String
   taxmonth As String
   licenseDate As String
   warrantyEffDate As String
   warrantyExpDate As String
   warrantyMeter As String
   pcCountry As String
   EQTypeCode As String
   eqTypeName As String
   eqMakeCode As String
   eqMakeName As String
   eqCapCode As String
   eqCapName As String
   enTypeCode  As String
   enTypeName As String
   eqModelCode As String
   eqModelName  As String
   enMakeCode As String
   enMakeName As String
   enModel As String
   color As String
   quanity As String
   recQTY  As String
   COST As String
   conCost As String
   MFGYear As String
   accessory As String
   supDonName  As String
   supDonAddr As String
   dealerName As String
   dealerAddr As String
   dimWidth As String
   dimLength As String
   dimHeight As String
   weight As String
   playLoad As String
   grossWT As String
   imageId As String
   imageType As String
   CreateUser As String
   createDateTime As String
   UpdateUser As String
   updateDateTime As String
   eqMoneyTypeName  As String
   refTypeName As String
   docDate As String
   receiptOrder As String
   warrantyRemark As String
   horsePower As String
   lubWarrantyEffDate As String
   lubWarrantyExpDate As String
   lubWarrantyMeter As String
   afterServiceRemark As String
   
   capacity As String
   createName As String
   createPos As String
   verifyName As String
   verifyPos As String
    f1281DId As String
'    แก้ไข 3 / 11 / 59
    EQGroupCode As String
    EQGroupName As String
End Type

Private equipCon() As myData_

Private Sub cboCreateName_Change()
On Error GoTo ErrHandle
   txtCreatePos.Text = cboCreateName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCreateName_Click()
On Error GoTo ErrHandle

   txtCreatePos.Text = cboCreateName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_oil_Change()
On Error GoTo ErrHandle

   txtType_oil_name.Text = ""
   cboType_oil.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_oil_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_oil_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cboType_oil.listindex <> -1 Then
      txtType_oil_name.Text = mAcboTypeOld_name(cboType_oil.listindex)
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboType_oil_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_oil_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = 13 Then
      If Trim$(cboType_oil.Text) = Trim$(mEN_TYPE_CODE) Then
         txtType_oil_name.Text = mEN_TYPE_NAME
      End If
   End If
End Sub

Private Sub cboType_oil_LostFocus()
On Error GoTo ErrHandle
Dim i As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(cboType_oil.Text) = "" Then GoTo BEFORE_EXIT
   If cboType_oil.ListCount <> 0 Then
      For i = 0 To cboType_oil.ListCount
         If cboType_oil.List(i) = cboType_oil.Text Then
            txtType_oil_name.Text = mAcboTypeOld_name(i)
            cboType_oil.listindex = i
         End If
      Next i
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboType_oil_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVerifyName_Change()
On Error GoTo ErrHandle

   txtVeriFyPos.Text = cboVerifyName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboVerifyName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVerifyName_Click()
On Error GoTo ErrHandle

   txtVeriFyPos.Text = cboVerifyName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboVerifyName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCap_id_Click()
On Error GoTo ErrHandle
Dim ErrCode As Long
Dim sData As String
Dim frm As frmEMSS131
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateEng_id Then GoTo BEFORE_EXIT


   Set frm = New frmEMSS131
   frm.gOPTION_STATUS = True
   frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtCap_id.Text = frm.EQ_CAP_CODE
         txtCap_name.Text = frm.EQ_CAP_NAME
      End If
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCap_id_Click")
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

   If Not MycmdDelete_Click Then GoTo BEFORE_EXIT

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

Private Function MycmdDelete_Click() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MycmdDelete_Click = False

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   If DeleteData Then
      iMode = initial
      Call ClearField
      mLock.UnlockUI
      If txtCon_no.enabled Then txtCon_no.SetFocus
   Else
      iMode = Ready
   End If

   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   Screen.MousePointer = vbDefault

   MycmdDelete_Click = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Function

Private Sub cmdCon_no_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MyCmdCon_noClick
   If mEQ_CON_ID <> "" Then
      cmdPrintEqCon.enabled = cBoolTag(cmdPrintEqCon.tag)
   Else
      cmdPrintEqCon.enabled = False
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCon_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyCmdCon_noClick() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS127
Dim conId As String
Dim i As Long

   Set frm = New frmEMSS127
   Load frm
'Filter by Budget_Equip_Type 23/03/2004
   frm.gBUDGET_EQUIP_TYPE = gSelectBudget

   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtCon_no.Text = frm.gCONNO
      conId = frm.gCONID
      If Not LoadDataCon_no Then
         iMode = initial
         Call ClearField
      Else
         iMode = Ready
      End If
      For i = 0 To EQ_COUNT
         If conId = equipCon(i).conId Then
            EQ_INDEX = i
            FillData
            Exit For
         End If
      Next i
   End If
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus
   Unload frm

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdDoc_noClick")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function

Private Function OpenDlgF128() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS199
Dim f1281DId As String
Dim i As Long

   Set frm = New frmEMSS199
   frm.gBUDGET_EQUIP_TYPE = gSelectBudget
   frm.gORG_ID = gUser.Org_ID
   frm.gORG_CENTER = gUser.org_center
   Load frm

   frm.Show vbModal
   If Not frm.SelectCancel Then
        If Trim$(frm.gF1281DID) = "" Then
            Unload frm
            GoTo BEFORE_EXIT
       End If
      Call ClearField
      f1281DId = frm.gF1281DID
      txtReceipt.id = f1281DId
      Call LoadDataF1281D
      
   End If

   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus
   Unload frm

   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdDoc_noClick")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
Dim ErrCode As Long
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS129
   frm.gOPTION_STATUS = True
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEng_id.Text = frm.gId
         txtEng_name.Text = frm.gDesc
         txtRent_id.Locked = False
         cmdRent.enabled = True
      End If
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEng_Make_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS130
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtMakeMotor_id.Text = frm.gBrandId
      txtMakeMotor_name.Text = frm.gBrandName
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_Make_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdExit_GotFocus()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub cmdMake_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS130
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtMake_id.Text = frm.gBrandId
      txtMake_name.Text = frm.gBrandName
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdModel_id_Click()
On Error GoTo ErrHandle
Dim sData As String
Dim frm As frmEMSS135
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateMake_id Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS135
   frm.gOPTION_STATUS = True
   frm.EQ_MAKE_CODE = Trim$(txtMake_id.Text)
   frm.EQ_MAKE_NAME = Trim$(txtMake_name.Text)
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtModel_id.Text = frm.gEng_name_id
      txtModel_name.Text = frm.gEng_name
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdModel_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub chkCmdNextPrev(Optional value As Boolean = True)
On Error GoTo ErrHandle

   If EQ_INDEX = 0 Then
      cmdPrevious.enabled = False
      cmdNext.enabled = value And cBoolTag(cmdNext.tag)
   ElseIf EQ_INDEX = EQ_COUNT - 1 Then
      cmdNext.enabled = False
      cmdPrevious.enabled = value And cBoolTag(cmdPrevious.tag)
   ElseIf EQ_COUNT = 0 Then
      cmdNext.enabled = False
      cmdPrevious.enabled = False
   ElseIf EQ_INDEX > 0 And EQ_INDEX < EQ_COUNT Then
      cmdNext.enabled = True And cBoolTag(cmdNext.tag)
      cmdPrevious.enabled = True And cBoolTag(cmdPrevious.tag)
   End If
   
   If EQ_COUNT = 1 Then cmdNext.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkCmdNextPrev")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdNext_Click()
On Error GoTo ErrHandle
   
   EQ_INDEX = EQ_INDEX + 1
   FillData
   chkCmdNextPrev
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdNext_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPicture_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS118
Dim mFileID As String
Dim mFileType As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS118

   If Trim$(txtCon_no.Text) = "" Then 'สัญญา/หนังสืออนุมัติ
      Call GetResMsg(0, GetMsg(Missing_Data, Label10.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCon_no.enabled Then txtCon_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If iMode = Ready Then
      frm.gFromShow = True
   Else
      frm.gFromShow = False
   End If

   frm.gCON_NO = Trim$(txtCon_no.Text)
   frm.gFileID = Trim$(mIMAGE_ID_OLD)
   frm.gFileType = Trim$(mIMAGE_TYPE_OLD)
   frm.gCON_ID = Trim$(mEQ_CON_ID)
   frm.gIMAGE_POSITION = Trim$(mIMAGE_POSITION)


   frm.Show vbModal

   mFileID = Trim$(frm.gFileID)
   mFileType = Trim$(frm.gFileType)

   mIMAGE_ID = mFileID
   mIMAGE_TYPE = mFileType
   mIMAGE_POSITION = Trim$(frm.gIMAGE_POSITION)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPicture_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrevious_Click()
On Error GoTo ErrHandle

   EQ_INDEX = EQ_INDEX - 1
   FillData
   chkCmdNextPrev

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrevious_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintEqCon_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim ErrCode As Long

   If Not Validate_Data Then GoTo BEFORE_EXIT
   Dim cls As New clsRptEMSR138
   cls.Show2Column = False
   cls.ReportCode = "EMSR138"
   Set mClsReport = cls
   
         '===== Service Parameter ==========
   Call mClsReport.AddParam(mEQ_CON_ID, "EQ_CON_ID")
   Call mClsReport.AddParam("", "EQ_CON_NO")
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
'   If chkToFile.value Then
'      frmPreview.mSVSP.SaveFile = True
'      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
'      Call frmPreview.mSVSP.OpenSaveFile
'   Else
'      frmPreview.mSVSP.SaveFile = False
'   End If

'############# Preview Report ################
   Call mClsReport.Previews(ErrCode)
   
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sRetDohID As String

Validate_Data = False

   If mEQ_CON_ID <> "" Then
      Validate_Data = True
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, "สัญญา / หนังสืออนุมัติเลขที่", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCon_no.enabled Then txtCon_no.SetFocus
      GoTo BEFORE_EXIT
   End If

Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR308")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMSR308", gErrhandler.LastErrMsg
End Function

Private Sub cmdRent_Click()
   On Error GoTo ErrHandle

   Dim frm As frmEMSS139
   Dim sData As String
   Dim name As String
   Dim sDoh As String
   Dim sMOF As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS139
   frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   frm.gOPTION_STATUS = True
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         If frm.RENT_GROUP_CODE <> "" Then
            If Not LoadDataRent_id(txtEng_id.Text, frm.RENT_GROUP_CODE, lblRentGroup.Caption, name, sDoh, sMOF) Then
               mLock.UnlockUI: If txtRent_id.enabled Then txtRent_id.SetFocus
               GoTo BEFORE_EXIT
            End If
            txtRent_id.Text = frm.RENT_GROUP_CODE
            txtRent_name.Text = name
            txtOld_Doh.Text = sDoh
            txtOld.Text = sMOF
         End If
      End If
   End If
   mLock.UnlockUI

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRent_Click")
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

   If Not MycmdSaveClick Then GoTo BEFORE_EXIT
   If mEQ_CON_ID <> "" Then
      cmdPrintEqCon.enabled = cBoolTag(cmdPrintEqCon.tag)
   Else
      cmdPrintEqCon.enabled = False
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

Private Function MycmdSaveClick() As Boolean
On Error GoTo ErrHandle

   MycmdSaveClick = False

   If Not ValidateData Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      iMode = Ready
   End If
   If iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
      iMode = Ready
      mCheckCon_no = ""
   End If

   If Trim$(mIMAGE_ID) <> "" And Trim$(mIMAGE_TYPE) <> "" Then
      If Trim$(mIMAGE_POSITION) <> "" Then
         Call AddImage_ToSever(mIMAGE_POSITION, mIMAGE_ID)
      End If
   Else
      If Trim$(mIMAGE_ID_OLD) <> "" Then
         Call DeleteImage_FromSever(CLng(mIMAGE_ID_OLD))
      End If
   End If

   If Not LoadDataCon_no Then Call ClearField:    iMode = initial
   Call SetButton(iMode)
   Call SetMode(Me, iMode)

   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus

   MycmdSaveClick = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSaveClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdSaveClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MyCmdCon_noClick
   If mEQ_CON_ID <> "" Then
      cmdPrintEqCon.enabled = cBoolTag(cmdPrintEqCon.tag)
   Else
      cmdPrintEqCon.enabled = False
   End If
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

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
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
Private Sub SetTab()
On Error GoTo ErrHandle

   cmdDate(mCONST_RECEIPT_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(mCONST_REQUEST_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(mCONST_LICENSE_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(mCONST_WARRANTY_EFF_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(mCONST_WARRANTY_EXP_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(mCONST_DOC_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(mCONST_LUB_WARRANTY_EFF_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(mCONST_LUB_WARRANTY_EXP_DATE).Picture = LoadResPicture("CALENDAR", 0)

   'tab
   Call stbDetail.AddMenu("รายละเอียดเครื่องจักรกล")
   Call stbDetail.AddMenu("ชื่อที่อยู่ผู้ขาย/ตัวแทนจำหน่าย")
   Call stbDetail.AddMenu("บริการหลังการขาย")
   Call stbDetail.AddMenu("ลงชื่อ")
   stbDetail.DrawImage

   fraMain.BackColor = COLOR_TAB_PANEL
   fraAdd_Cus.BackColor = COLOR_TAB_PANEL
   fraDetail_Car.BackColor = COLOR_TAB_PANEL
   fraService.BackColor = COLOR_TAB_PANEL
   fraCreateName.BackColor = COLOR_TAB_PANEL
   fraMain.Width = 11500 '11055
   fraAdd_Cus.Width = 11055
   fraDetail_Car.Width = 11055
   fraService.Width = 11055

   
   fraMain.left = 90
   fraMain.Top = 4515
   fraMain.Height = 1695

   fraAdd_Cus.Top = 150
   fraAdd_Cus.left = 60
   fraAdd_Cus.Width = 11415
   fraAdd_Cus.Height = 1500

   fraService.Top = fraAdd_Cus.Top
   fraService.left = fraAdd_Cus.left
   fraService.Width = fraAdd_Cus.Width
   fraService.Height = fraAdd_Cus.Height
   
   fraDetail_Car.Top = fraAdd_Cus.Top
   fraDetail_Car.left = fraAdd_Cus.left
   fraDetail_Car.Width = fraAdd_Cus.Width
   fraDetail_Car.Height = fraAdd_Cus.Height
   
   fraCreateName.Top = fraAdd_Cus.Top
   fraCreateName.left = fraAdd_Cus.left
   fraCreateName.Width = fraAdd_Cus.Width
   fraCreateName.Height = fraAdd_Cus.Height

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   Err.Raise gErrhandler.LastErrNo, "setTab", gErrhandler.LastErrMsg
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
   cmdCon_no.tag = "SEARCH"
   cmdNext.tag = "SEARCH"
   cmdPrevious.tag = "SEARCH"
   cmdPrintEqCon.tag = "PRINT-EQUIP"
   
   Call InitForm_Style(Me, True, True, True)
   Call SetTab
   Call loadGOfficer

   BUDGET_EQUIP_TYPE = gSelectBudget
   Org_ID = gUser.Org_ID
   org_center = gUser.org_center

   stbDetail.Selected(0) = True
   stbDetail.ShowMenu
   Call SetCombo
   iMode = initial
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   

   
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

Private Sub SetEnabled(pEnable As Boolean)
On Error GoTo ErrHandle
Dim obj As control

   iMode = initial
   Call SetButton(iMode)
   Call SetMode(Me, iMode)

   For Each obj In Controls
      If TypeOf obj Is textbox Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is CommandButton Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is ComboBox Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is CommandButton Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is Frame Then
         obj.enabled = pEnable
      End If
   Next

   cmdExit.enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabled")
   Err.Raise gErrhandler.LastErrNo, "SetEnabled", gErrhandler.LastErrMsg
End Sub
Private Function SetCombo() As Boolean
On Error GoTo ErrHandle

   SetCombo = False

      Call AddTaxDate(Me) 'งวดภาษี
      Call LoadCboTypeMoney
      Call LoadDataType_id    'รหัสต้นกำลัง
      Call LoadCboOK   'วิธีการได้มา

   SetCombo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCombo")
   Err.Raise gErrhandler.LastErrNo, "SetCombo", gErrhandler.LastErrMsg
End Function
Private Function bLockedInput(bLock As Boolean)

   txtReceipt.Locked = bLock


End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการนำใบเบิกจากระบบจัดซื้อเครื่องจักรกลมาทำการบันทึกสัญญาหรือไม่", vbOKCancel, MSG_TITLE_QUESTION) = vbOK Then
      Call OpenDlgF128
        If mF1281_D_ID <> "" Then
           iMode = Add
        Else
           iMode = initial
        End If
   Else
        Call ClearField
         iMode = Add
   End If


   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   If txtEng_id.Text = "" Then
      cmdRent.enabled = False
      txtRent_id.Locked = True
   End If
   Call GetLastVerifyName
   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus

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

   If iMode = Add Then
      Call ClearField
      iMode = initial
   ElseIf iMode = edit Then
      txtCon_no.Text = mCheckCon_no
      mCheckCon_no = ""
      Call ClearFieldNonHeader
      If Not LoadDataCon_no Then iMode = initial: GoTo BEFORE_EXIT
      iMode = Ready
   Else
      iMode = Ready
   End If
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus
   If mEQ_CON_ID <> "" Then
      cmdPrintEqCon.enabled = cBoolTag(cmdPrintEqCon.tag)
   Else
      cmdPrintEqCon.enabled = False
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mCheckCon_no = Trim$(txtCon_no.Text)
   iMode = edit
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   If txtEng_id.Locked Then
      cmdRent.enabled = False
      txtRent_id.Locked = True
   End If
   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
Call stbDetail.UsrTabTerminate_EX
   Set mLock = Nothing
'   Set frmEMSS118 = Nothing
'   Set frmEMSS127 = Nothing
'   Set frmEMSS129 = Nothing
'   Set frmEMSS130 = Nothing
'   Set frmEMSS131 = Nothing
'   Set frmEMSS135 = Nothing
   Set frmEMSS101 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub



Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub stbDetail_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   fraService.Visible = False
   fraAdd_Cus.Visible = False
   fraDetail_Car.Visible = False
   fraCreateName.Visible = False
         
   Select Case Index

      Case 0 'ข้อมูลอุปกรณ์ประจำรถ
         fraDetail_Car.Visible = True
      Case 1 'ข้อมูลชื่อที่อยู่ ผู้บริจาค / ตัวแทนจำหน่าย
         fraAdd_Cus.Visible = True
      Case 2
         fraService.Visible = True
      Case 3
         fraCreateName.Visible = True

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
Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle

Dim obj As control

   With frmEMSS101
      .cmdAdd.Top = 6740
      .cmdEdit.Top = 6740
      .cmdDelete.Top = 6740
      .cmdSave.Top = 6740
      .cmdCancel.Top = 6740
      .cmdSearch.Top = 6740
      .cmdSave.Top = 6740
      .cmdExit.Top = 6740
   End With
   lblREC_QTY.Visible = False
   lblREC_QTY2.Visible = False
   txtREC_QTY.Visible = False

   Select Case p_iActMode
      Case initial
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = True
               obj.ForeColor = &H0&
            End If
            If TypeOf obj Is CommandButton Then
               obj.enabled = False
            End If
            If TypeOf obj Is ComboBox Then
               obj.Text = ""
               obj.enabled = False
               obj.listindex = -1
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               obj.Text = gConstMskDate
               If obj.name = mskDate(0).name Then cmdDate(obj.Index).enabled = False
            End If
            
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            
         Next obj
         cmdPicture.enabled = False
         chkCmdNextPrev (False)
         cmdPicture.Caption = "แสดงภาพถ่าย"
         cmdCon_no.enabled = cBoolTag(cmdCon_no.tag)
         txtCon_no.Locked = False
         txtModel_name.enabled = False

         Call SetEnabletextBox
         If mEQ_CON_ID <> "" Then
            cmdPrintEqCon.enabled = cBoolTag(cmdPrintEqCon.tag)
         Else
            cmdPrintEqCon.enabled = False
         End If
         cmdPrintEqCon.enabled = False
      Case Add
                For Each obj In Me
                   If TypeOf obj Is SmartTextBox And obj.name <> txtOld_Doh.name And obj.name <> txtOld.name Then
                        obj.enabled = True
                        obj.Locked = False
                         If mF1281_D_ID <> "" Then
                           txtReceipt.Locked = True
                           txtEng_Count.Locked = True
                           txtEng_Cost.Locked = True
                        End If
                End If
                   If TypeOf obj Is CommandButton Then
                      obj.enabled = True
                   End If
                   If TypeOf obj Is ComboBox Then
                        If mF1281_D_ID <> "" And (obj.name = cboType_Money.name Or obj.name = cboOk.name) Then
                            obj.Locked = True
                        Else
                           obj.Text = ""
                           obj.Locked = False
                           obj.enabled = True
                           obj.listindex = -1
                        End If
                      
                   End If
                   If TypeOf obj Is MaskEdBox Then
                        If mF1281_D_ID <> "" Then
                            obj.enabled = True
                            If obj.name = mskDate(0).name Then cmdDate(obj.Index).enabled = True
                        Else
                            obj.enabled = True
                            obj.Text = gConstMskDate
                            If obj.name = mskDate(0).name Then cmdDate(obj.Index).enabled = True
                        End If
                      
                   End If
                   If TypeOf obj Is ComboSelect Then
                      obj.Locked = False
                   End If
                Next obj
         
         cmdPicture.enabled = True
         chkCmdNextPrev (True)
         
         cmdNext.enabled = False
         cmdPrevious.enabled = False
         
         cmdPicture.Caption = "เพิ่ม/แก้ไข ภาพถ่าย"
         cmdCon_no.enabled = False
         txtCon_no.Locked = False
         txtRecieptOrder.enabled = True
         Call SetEnabletextBox
         cmdPrintEqCon.enabled = False
         Call SetButtonF1281D
         
         
      Case edit

         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> txtOld_Doh.name And obj.name <> txtOld.name Then
               obj.enabled = True
               obj.Locked = False
               obj.ForeColor = &H0&
            End If
            If TypeOf obj Is CommandButton Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               If obj.name = mskDate(0).name Then cmdDate(obj.Index).enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
         Next obj
         cmdModel_id.enabled = True
         cmdEng_Make.enabled = True
         cmdPicture.enabled = True
         chkCmdNextPrev (True)
         cmdNext.enabled = False
         cmdPrevious.enabled = False
         cmdPicture.Caption = "เพิ่ม/แก้ไข ภาพถ่าย"
         cmdCon_no.enabled = False
         txtCon_no.Locked = False
         txtRecieptOrder.enabled = True
         
         cmdDate(0).enabled = False
         mskDate(0).enabled = False
         txtEng_Cost.Locked = True
'         txtOld_Doh.Locked = True
         
         Call SetEnabletextBox
         Call SetButtonNonEdit
         Call SetButtonF1281D
         cmdPrintEqCon.enabled = False
         

         
      Case Ready

         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.ForeColor = &H0&
               obj.enabled = True
               obj.Locked = True

            End If
            If TypeOf obj Is CommandButton Then
               obj.enabled = False
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               If obj.name = mskDate(0).name Then cmdDate(obj.Index).enabled = False
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
         Next obj
         cmdPicture.enabled = True
         chkCmdNextPrev (True)
         cmdPicture.Caption = "แสดงภาพถ่าย"
         cmdCon_no.enabled = cBoolTag(cmdCon_no.tag)
         txtCon_no.Locked = False
         txtModel_name.enabled = False
         txtRecieptOrder.enabled = False
         Call SetEnabletextBox
         Call SetButtonNonEdit
         cmdPrintEqCon.enabled = cBoolTag(cmdPrintEqCon.tag)
   End Select
   txtTotalOrder.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Sub SetEnabletextBox()
On Error GoTo ErrHandle

   txtEng_name.enabled = False
   txtCap_name.enabled = False
   txtType_oil_name.enabled = False
   txtMake_name.enabled = False
   txtModel_name.enabled = False
   txtMakeMotor_name.enabled = False
   txtCreateUser.enabled = False
   txtCreateDate.enabled = False
   txtUpdateUser.enabled = False
   txtUpdateDate.enabled = False
   txtRent_name.enabled = False
   txtOld_Doh.enabled = False
   txtOld.enabled = False

   txtEng_name.Locked = True
   txtCap_name.Locked = True
   txtType_oil_name.Locked = True
   txtMake_name.Locked = True
   txtModel_name.Locked = True
   txtMakeMotor_name.Locked = True
   txtCreateUser.Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True
   txtRent_name.Locked = True
   txtOld_Doh.Locked = True
   txtOld.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnable")
   Err.Raise gErrhandler.LastErrNo, "SetEnable", gErrhandler.LastErrMsg
End Sub
Private Sub ClearFieldNonHeader()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> txtCon_no.name Then
          obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listindex = -1
      End If
      If TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   mF1281_D_ID = ""
   mEQ_CON_ID = "": mOUT_EQ_COUNT = ""
   mREC_QTY = "": mREF_TYPE_CODE_OLD = ""
   mEQ_MONEY_TYPE_CODE_OLD = "": mREF_TYPE_NAME_OLD = ""
   mEQ_MONEY_TYPE_NAME_OLD = ""
   mIMAGE_ID = "": mIMAGE_TYPE = ""
   mIMAGE_ID_OLD = "": mIMAGE_TYPE_OLD = ""
   mIMAGE_POSITION = ""

   mEQ_TYPE_CODE_OLD = ""
   mEQ_CAP_CODE_OLD = ""
   mEQ_MAKE_CODE_OLD = ""
   mEQ_MODEL_CODE_OLD = ""
   mEN_MAKE_CODE_OLD = ""

   mEQ_TYPE_NAME_OLD = ""
   mEQ_CAP_NAME_OLD = ""
   mEQ_MAKE_NAME_OLD = ""
   mEQ_MODEL_NAME_OLD = ""
   mEN_MAKE_NAME_OLD = ""

   mEN_TYPE_CODE = ""
   mEN_TYPE_NAME = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldNonHeader", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
   Call ClearFieldNonHeader
   txtCon_no.Text = ""
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearDataNoclearCon_no()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtCon_no" Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
      If TypeOf obj Is ComboBox Then
          obj.Text = ""
         obj.listindex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next

   
   mF1281_D_ID = "": mEQ_CON_ID = "": mOUT_EQ_COUNT = ""
   mREC_QTY = "": mREF_TYPE_CODE_OLD = ""
   mEQ_MONEY_TYPE_CODE_OLD = "": mREF_TYPE_NAME_OLD = ""
   mEQ_MONEY_TYPE_NAME_OLD = ""
   mIMAGE_ID = "": mIMAGE_TYPE = ""
   mIMAGE_ID_OLD = "": mIMAGE_TYPE_OLD = ""
   mIMAGE_POSITION = ""

   mEQ_TYPE_CODE_OLD = ""
   mEQ_CAP_CODE_OLD = ""
   mEQ_MAKE_CODE_OLD = ""
   mEQ_MODEL_CODE_OLD = ""
   mEN_MAKE_CODE_OLD = ""

   mEQ_TYPE_NAME_OLD = ""
   mEQ_CAP_NAME_OLD = ""
   mEQ_MAKE_NAME_OLD = ""
   mEQ_MODEL_NAME_OLD = ""
   mEN_MAKE_NAME_OLD = ""

   mEN_TYPE_CODE = ""
   mEN_TYPE_NAME = ""

   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataNoclearCon_no")
   Err.Raise gErrhandler.LastErrNo, "ClearDataNoclearCon_no", gErrhandler.LastErrMsg
End Sub

Property Get sForm() As String
   sForm = msForm
End Property

Private Function ValidateEng_id() As Boolean
On Error GoTo ErrHandle

   ValidateEng_id = False

   If txtEng_id.Locked = True Then ValidateEng_id = True: GoTo BEFORE_EXIT

   If Trim$(txtEng_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEng_id.enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtEng_id.Text) Or Len(Trim$(txtEng_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label1.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEng_id.enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtEng_id.Text) <> Trim$(mEQ_TYPE_CODE_OLD) Then
      If Not LoadDataEng_id Then
         mLock.UnlockUI
         If txtEng_id.enabled Then txtEng_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      txtEng_name.Text = mEQ_TYPE_NAME_OLD
   End If
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataEng_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadDataEng_id = False

   sID = Trim$(txtEng_id.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label1.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลรหัสเครื่องจักรกลไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสเครื่องจักรกลเป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      txtEng_name.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   End If

   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function

Private Sub txtCap_id_Change()
On Error GoTo ErrHandle
   txtCap_name.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtCap_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCap_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtCap_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtCap_id.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id Then txtCap_id.Text = "": GoTo BEFORE_EXIT
      If Not ValidateCap_id Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtCap_id_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   If Trim$(txtCap_id.Text) = "" Then GoTo BEFORE_EXIT
'   If Not ValidateEng_id Then txtCap_id.Text = "": GoTo BEFORE_EXIT
'   If Not ValidateCap_id Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_Detail_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCar_Detail)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Detail_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_Size_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCar_Size(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Size_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtCar_Size_LostFocus(index As Integer)
'On Error GoTo ErrHandle
'Parinya 05/06/2004
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If Trim$(txtCar_Size(index).Text) = "" Then GoTo BEFORE_EXIT
'   txtCar_Size(index).Text = Format_Number(txtCar_Size(index).Text, 0, True)
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Size_LostFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtCar_w1_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCar_w1)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_w1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_w1_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtCar_w1.Text) = "" Then GoTo BEFORE_EXIT
   If KeyAscii = 46 Then
      If InStr("1", txtCar_w1.Text, ".") <> 0 Then KeyAscii = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_w1_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_w1_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtCar_w1.Text) = "" Then GoTo BEFORE_EXIT
   txtCar_w1.Text = Format_Number(txtCar_w1.Text, 2, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_w1_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_Weigth_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCar_Weigth)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Weigth_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_Weigth_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Trim$(txtCar_Weigth.Text) = "" Then GoTo BEFORE_EXIT
   If KeyAscii = 46 Then
      If InStr("1", txtCar_Weigth.Text, ".") <> 0 Then KeyAscii = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Weigth_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_Weigth_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtCar_Weigth.Text) = "" Then GoTo BEFORE_EXIT
   txtCar_Weigth.Text = Format_Number(txtCar_Weigth.Text, 2, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Weigth_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtCar_Weigth_Sum_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCar_Weigth_Sum)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Weigth_Sum_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_Weigth_Sum_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If



   If Trim$(txtCar_Weigth_Sum.Text) = "" Then GoTo BEFORE_EXIT
   If KeyAscii = 46 Then
      If InStr("1", txtCar_Weigth_Sum.Text, ".") <> 0 Then KeyAscii = 0
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Weigth_Sum_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_Weigth_Sum_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtCar_Weigth_Sum.Text) = "" Then GoTo BEFORE_EXIT
   txtCar_Weigth_Sum.Text = Format_Number(txtCar_Weigth_Sum.Text, 2, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_Weigth_Sum_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtColor_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtColor)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtColor_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtColor_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCon_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   Call ClearDataNoclearCon_no
   iMode = initial
   Call SetButton(iMode)
   Call SetMode(Me, iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCon_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCon_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtCon_no_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCon_no_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode = Add Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Trim$(txtCon_no.Text) = "" Then GoTo BEFORE_EXIT
      If Not CheckKeyDown_Permission(cmdCon_no.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Not LoadDataCon_no Then Call ClearDataNoclearCon_no: GoTo BEFORE_EXIT
      iMode = Ready
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
   End If
   If mEQ_CON_ID <> "" Then
      cmdPrintEqCon.enabled = cBoolTag(cmdPrintEqCon.tag)
   Else
      cmdPrintEqCon.enabled = False
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtContractCost_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtContractCost)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtContractCost_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtContractCost_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtContractCost_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtContractCost.Text) = "" Then GoTo BEFORE_EXIT
   If KeyAscii = 46 Then
      If InStr("1", txtContractCost.Text, ".") <> 0 Then KeyAscii = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtContractCost_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtContractCost_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtContractCost.Text) = "" Then GoTo BEFORE_EXIT
   txtContractCost.Text = Format_Number(txtContractCost.Text, 2, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtContractCost_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtcountry_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtcountry)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtcountry_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtcountry_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDealer_Add_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDealer_Add)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDealer_Add_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDealer_name_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDealer_name)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDealer_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEng_Cost_Change()
On Error GoTo ErrHandle
   Dim total As Double

   
   If Trim$(txtEng_Cost.Text) = "" Then GoTo BEFORE_EXIT
   If txtEng_Cost.Locked Then GoTo BEFORE_EXIT

   total = val(Unformat_Money(txtEng_Count.Text)) * val(Unformat_Money(txtEng_Cost.Text))
   
   If total = 0 Then
      txtContractCost.Text = "0.00"
   Else
      txtContractCost.Text = Format_Money(str(total))
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_Cost_Change")
   Err.Raise gErrhandler.LastErrNo, "txtEng_Cost_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtEng_Cost_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_Cost)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_Cost_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtEng_Cost_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Sub txtEng_Count_LostFocus()
On Error GoTo ErrHandle

   txtEng_Count.Text = Format_Number(txtEng_Count.Text, 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_Count_LostFocus")
   Err.Raise gErrhandler.LastErrNo, "txtamt_LostFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtEng_Cost_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtEng_Cost.Text) = "" Then GoTo BEFORE_EXIT
   If KeyAscii = 46 Then
      If InStr("1", txtEng_Cost.Text, ".") <> 0 Then KeyAscii = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_Cost_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEng_Cost_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtEng_Cost.Text = Format_Number(txtEng_Cost.Text, 2, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_Cost_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEng_Count_Change()
On Error GoTo ErrHandle
Dim total As Double
      If txtEng_Cost.Locked Then GoTo BEFORE_EXIT
      total = val(Unformat_Money(txtEng_Count.Text)) * val(Unformat_Money(txtEng_Cost.Text))
          
      If total = 0 Then
         txtContractCost.Text = "0.00"
      Else
         txtContractCost.Text = Format_Money(str(total))
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_Count_Change")
   Err.Raise gErrhandler.LastErrNo, "txtEng_Count_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtEng_Count_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_Count)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_Count_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtEng_Count_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtEng_id_Change()
On Error GoTo ErrHandle
   txtEng_name.Text = ""
   txtCap_id.Text = ""
   txtCap_name.Text = ""
   txtRent_id.Locked = True
   cmdRent.enabled = False
   txtRent_id.Text = ""
   txtRent_name.Text = ""
   txtOld_Doh.Text = ""
   txtOld.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtEng_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtEng_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtEng_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtEng_id_LostFocus()
On Error GoTo ErrHandle
   If txtEng_id.Text <> "" Then
        txtRent_id.Locked = False
        cmdRent.enabled = True
   Else
      txtRent_id.Locked = True
      cmdRent.enabled = False
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_LostFocus")
   Err.Raise gErrhandler.LastErrNo, "txtEng_id_LostFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtRent_id_Change()
On Error GoTo ErrHandle
   txtRent_name.Text = ""
   txtOld_Doh.Text = ""
   txtOld.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtEng_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtRent_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim name As String
   Dim sDoh As String
   Dim sMOF As String

   If KeyCode = vbKeyReturn Then
      If txtEng_name.Text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

      If Trim$(txtRent_id.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataRent_id(txtEng_id.Text, txtRent_id.Text, lblRentGroup.Caption, name, sDoh, sMOF) Then
         mLock.UnlockUI: If txtRent_id.enabled Then txtRent_id.SetFocus
         GoTo BEFORE_EXIT
      End If
      txtRent_name.Text = name
      txtOld_Doh.Text = sDoh
      txtOld.Text = sMOF

   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEng_id.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
      txtRent_id.Locked = False
      cmdRent.enabled = True
   End If
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateCap_id() As Boolean
On Error GoTo ErrHandle
ValidateCap_id = False

   If txtCap_id.Locked = True Then ValidateCap_id = True: GoTo BEFORE_EXIT

   Select Case Len(Trim$(txtCap_id.Text))
      Case Is = 0
         Call GetResMsg(0, GetMsg(Missing_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCap_id.enabled Then txtCap_id.SetFocus
         GoTo BEFORE_EXIT
      Case Is < 1 Or Not IsNumeric(txtCap_id.Text)
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCap_id.enabled Then txtCap_id.SetFocus
         GoTo BEFORE_EXIT
   End Select

   If Trim$(txtCap_id.Text) <> Trim$(mEQ_CAP_CODE_OLD) Then
      If Not LoadDataCap_id Then
         mLock.UnlockUI
         If txtCap_id.enabled Then txtCap_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      txtCap_name.Text = mEQ_CAP_NAME_OLD
   End If

   ValidateCap_id = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCap_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateCap_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataCap_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sCode As String

   LoadDataCap_id = False

   sID = Trim$(txtEng_id.Text)
   sCode = Trim$(txtCap_id.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipCap", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label5.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลรหัสสมรรถนะไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสสมรรถนะเป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      txtCap_name.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   End If

   LoadDataCap_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCap_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCap_id", gErrhandler.LastErrMsg
End Function

Private Sub txtMake_id_Change()
On Error GoTo ErrHandle
   txtMake_name.Text = ""
   txtModel_id.Text = ""
   txtModel_name.Text = ""
   mEQ_MAKE_CODE_OLD = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtMake_id_Change", gErrhandler.LastErrMsg
End Sub
Private Sub txtMake_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMake_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtMake_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtMake_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtMake_id.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateMake_id Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtMakeMotor_id_Change()
 On Error GoTo ErrHandle
   txtMakeMotor_name.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeMotor_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtMakeMotor_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtMakeMotor_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMakeMotor_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeMotor_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtMakeMotor_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtMakeMotor_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtMakeMotor_id.Text) = "" Then GoTo BEFORE_EXIT
      If ValidateMark_Moter_id Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeMotor_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtMeter_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMeter)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMeter_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtMeter_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtModel_id_Change()
On Error GoTo ErrHandle
   txtModel_name.Text = ""
   mEQ_MODEL_CODE_OLD = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtModel_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtModel_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtModel_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtModel_id_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Sub txtModel_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtModel_id.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateMake_id Then txtModel_id.Text = "": GoTo BEFORE_EXIT
      If Not ValidateModel_id Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtModel_Motor_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtModel_Motor)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Motor_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtModel_Motor_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtOld_Doh_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtOld_Doh)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOld_Doh_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtOld_Doh_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtOld_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtOld)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOld_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtOld_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtReceipt_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtReceipt)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReceipt_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtReceipt_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtVendor_Add_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtVendor_Add)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVendor_Add_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVendor_name_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtVendor_name)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVendor_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Product_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtYear_Product)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Product_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear_Product_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Function ValidateMake_id() As Boolean
On Error GoTo ErrHandle
Dim sName As String
ValidateMake_id = False

   If txtMake_id.Locked = True Then ValidateMake_id = True: GoTo BEFORE_EXIT

   If Trim$(txtMake_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMake_id.enabled Then txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtMake_id.Text) Or Len(Trim$(txtMake_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label2.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMake_id.enabled Then txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
'   If Trim$(txtMake_id.Text) <> Trim$(mEQ_MAKE_CODE_OLD) Then
      If Not LoadDataMake_id(txtMake_id.Text, Label2.Caption, sName) Then
         mLock.UnlockUI
         If txtMake_id.enabled Then txtMake_id.SetFocus
         GoTo BEFORE_EXIT
      Else
         txtMake_name.Text = sName
         mEQ_MAKE_CODE_OLD = txtMake_id.Text
      End If
'   Else
'      txtMake_name.Text = mEQ_MAKE_NAME_OLD
'   End If

ValidateMake_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMake_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMake_id", gErrhandler.LastErrMsg
End Function
Private Function ValidateMark_Moter_id() As Boolean
On Error GoTo ErrHandle
Dim sName As String
ValidateMark_Moter_id = False

   If txtMakeMotor_id.Locked = True Then ValidateMark_Moter_id = True: GoTo BEFORE_EXIT

   If Trim$(txtMakeMotor_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label9.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMakeMotor_id.enabled Then txtMakeMotor_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtMakeMotor_id.Text) Or Len(Trim$(txtMakeMotor_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label9.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMakeMotor_id.enabled Then txtMakeMotor_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtMakeMotor_id.Text) <> Trim$(mEN_MAKE_CODE_OLD) Then
      If Not LoadDataMake_id(txtMakeMotor_id.Text, Label4.Caption, sName) Then
         mLock.UnlockUI
         If txtMakeMotor_id.enabled Then txtMakeMotor_id.SetFocus
         GoTo BEFORE_EXIT
      Else
         txtMakeMotor_name.Text = sName
      End If
   Else
       txtMakeMotor_name.Text = mEN_MAKE_NAME_OLD
   End If

ValidateMark_Moter_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMark_Moter_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMark_Moter_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataMake_id(ByRef sModel As String, ByRef sLabel As String, ByRef sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sBrandId As String

   LoadDataMake_id = False

   sBrandId = Trim$(sModel)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , sLabel) Then GoTo BEFORE_EXIT

   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูล" & sLabel & "ไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูล" & sLabel & "เป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      sName = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   End If

   LoadDataMake_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataModel_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sEngId As String
Dim SEND_NAME As String

   LoadDataModel_id = False

   sEngId = Trim$(txtMake_id.Text)
   SEND_NAME = Trim$(txtModel_id.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sEngId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_CODE", SEND_NAME) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipModel", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipModel" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label3.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลรุ่นเครื่องจักรกลไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรุ่นเครื่องจักรกลเป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      txtModel_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MODEL_NAME")
   End If


   LoadDataModel_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataModel_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataModel_id", gErrhandler.LastErrMsg
End Function
Private Function ValidateModel_id() As Boolean
On Error GoTo ErrHandle
ValidateModel_id = False

   If txtModel_id.Locked = True Then ValidateModel_id = True: GoTo BEFORE_EXIT

   If Trim$(txtModel_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtModel_id.enabled Then txtModel_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtModel_id.Text) <> Trim$(mEQ_MODEL_CODE_OLD) Then
      If Not LoadDataModel_id Then
         mLock.UnlockUI
         If txtModel_id.enabled Then txtModel_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      txtModel_name.Text = mEQ_MODEL_NAME_OLD
   End If

ValidateModel_id = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateModel_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateModel_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataCon_no() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim Colcount As Long
Dim lRows As Long
Dim lCols As Long
Dim bEOF As Boolean
Dim sData As String
Dim sCon_no As String
Dim sTypeMoney As String
Dim sOk As String
Dim sTaxMonth As String
Dim i As Long
   EQ_INDEX = 0
   EQ_COUNT = 0
   mIMAGE_ID = "": mIMAGE_TYPE = ""
   mIMAGE_ID_OLD = "": mIMAGE_TYPE_OLD = ""
   mIMAGE_POSITION = ""

   LoadDataCon_no = False

   sCon_no = Trim$(txtCon_no.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", sCon_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT


   If Not CallService(gSaSc, "E1_GetEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label10.Caption) Then GoTo BEFORE_EXIT

   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Rowcount = val(sData)
   mOUT_EQ_COUNT = gSaSc.SASDGetValue(rcode, "OUT_EQ_COUNT")        ' ตรวจสอบว่ามีการคำนวณค่าเสือมไปแล้ว
   
   ReDim equipCon(0 To Rowcount) As myData_
      
   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)


      equipCon(lRows).conId = GetParam(sData, lCols, bEOF)
      equipCon(lRows).conNo = GetParam(sData, lCols, bEOF)
      
      equipCon(lRows).partReqNo = GetParam(sData, lCols, bEOF)
      equipCon(lRows).partReqDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).receiptDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).budgetEqType = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqMoneyTypeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).refTypeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).ecoLifeMof = GetParam(sData, lCols, bEOF)
      equipCon(lRows).ecoLifeDoh = GetParam(sData, lCols, bEOF)
      equipCon(lRows).ecoLifeIn = GetParam(sData, lCols, bEOF)
      equipCon(lRows).taxmonth = GetParam(sData, lCols, bEOF)
      equipCon(lRows).licenseDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).warrantyEffDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).warrantyExpDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).warrantyMeter = GetParam(sData, lCols, bEOF)
      equipCon(lRows).pcCountry = GetParam(sData, lCols, bEOF)
      
      equipCon(lRows).EQTypeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqTypeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqMakeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqMakeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqCapCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqCapName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enTypeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enTypeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqModelCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqModelName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enMakeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enMakeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enModel = GetParam(sData, lCols, bEOF)
      equipCon(lRows).color = GetParam(sData, lCols, bEOF)
      equipCon(lRows).quanity = GetParam(sData, lCols, bEOF)
      equipCon(lRows).recQTY = GetParam(sData, lCols, bEOF)
      equipCon(lRows).COST = GetParam(sData, lCols, bEOF)
      


      equipCon(lRows).MFGYear = GetParam(sData, lCols, bEOF)
      equipCon(lRows).accessory = GetParam(sData, lCols, bEOF)
      equipCon(lRows).supDonName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).supDonAddr = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dealerName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dealerAddr = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dimWidth = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dimLength = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dimHeight = GetParam(sData, lCols, bEOF)
      equipCon(lRows).weight = GetParam(sData, lCols, bEOF)
      equipCon(lRows).playLoad = GetParam(sData, lCols, bEOF)
      equipCon(lRows).grossWT = GetParam(sData, lCols, bEOF)
      equipCon(lRows).imageId = GetParam(sData, lCols, bEOF)
      equipCon(lRows).imageType = GetParam(sData, lCols, bEOF)
      equipCon(lRows).CreateUser = GetParam(sData, lCols, bEOF)
      equipCon(lRows).createDateTime = GetParam(sData, lCols, bEOF)
      equipCon(lRows).UpdateUser = GetParam(sData, lCols, bEOF)
      equipCon(lRows).updateDateTime = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqMoneyTypeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).refTypeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).docDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).receiptOrder = GetParam(sData, lCols, bEOF)
      equipCon(lRows).warrantyRemark = GetParam(sData, lCols, bEOF)
      equipCon(lRows).horsePower = GetParam(sData, lCols, bEOF)
      equipCon(lRows).lubWarrantyEffDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).lubWarrantyExpDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).lubWarrantyMeter = GetParam(sData, lCols, bEOF)
      equipCon(lRows).afterServiceRemark = GetParam(sData, lCols, bEOF)
      equipCon(lRows).capacity = GetParam(sData, lCols, bEOF)
      equipCon(lRows).createName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).createPos = GetParam(sData, lCols, bEOF)
      equipCon(lRows).verifyName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).verifyPos = GetParam(sData, lCols, bEOF)
      equipCon(lRows).f1281DId = GetParam(sData, lCols, bEOF)
      equipCon(lRows).conCost = GetParam(sData, lCols, bEOF)
      equipCon(lRows).EQGroupCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).EQGroupName = GetParam(sData, lCols, bEOF)
      
      
      
      
      EQ_COUNT = EQ_COUNT + 1
      If bEOF Then Exit For
   Next lRows
   
   If EQ_COUNT = 1 Then
      cmdNext.enabled = False
      cmdPrevious.enabled = False
   End If
   
   cmdPrevious.enabled = False
   FillData
   LoadDataCon_no = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCon_no")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCon_no", gErrhandler.LastErrMsg
End Function

Private Function LoadDataF1281D() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim Colcount As Long
Dim lRows As Long
Dim lCols As Long
Dim bEOF As Boolean
Dim sData As String
Dim sF1281DId As String
Dim sTypeMoney As String
Dim sOk As String
Dim sTaxMonth As String
Dim i As Long
   EQ_INDEX = 0
   EQ_COUNT = 0
   mIMAGE_ID = "": mIMAGE_TYPE = ""
   mIMAGE_ID_OLD = "": mIMAGE_TYPE_OLD = ""
   mIMAGE_POSITION = ""

   LoadDataF1281D = False

    sF1281DId = Trim$(txtReceipt.id)
    

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "F1281_D_ID", sF1281DId) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label10.Caption) Then GoTo BEFORE_EXIT

   ReDim equipCon(1) As myData_
      lRows = 0
      equipCon(lRows).f1281DId = gSaSc.SASDGetValue(rcode, "F1281_D_ID")
      equipCon(lRows).docDate = gSaSc.SASDGetValue(rcode, "DOC_DATE")
      equipCon(lRows).receiptDate = gSaSc.SASDGetValue(rcode, "RECEIPT_DATE")
      equipCon(lRows).receiptOrder = gSaSc.SASDGetValue(rcode, "RECEIPT_ORDER")
      equipCon(lRows).partReqNo = gSaSc.SASDGetValue(rcode, "PART_REQUEST_NO")
      equipCon(lRows).partReqDate = gSaSc.SASDGetValue(rcode, "PART_REQUEST_DATE")
      equipCon(lRows).budgetEqType = gSaSc.SASDGetValue(rcode, "BUDGET_EQUIP_TYPE")
      equipCon(lRows).eqMoneyTypeCode = gSaSc.SASDGetValue(rcode, "EQ_MONEY_TYPE_CODE")
      equipCon(lRows).eqMoneyTypeName = gSaSc.SASDGetValue(rcode, "EQ_MONEY_TYPE_NAME")
      equipCon(lRows).refTypeCode = gSaSc.SASDGetValue(rcode, "REF_TYPE_CODE")
      equipCon(lRows).refTypeName = gSaSc.SASDGetValue(rcode, "REF_TYPE_NAME")
      equipCon(lRows).pcCountry = gSaSc.SASDGetValue(rcode, "PC_COUNTRY")
      equipCon(lRows).EQTypeCode = gSaSc.SASDGetValue(rcode, "EQ_TYPE_CODE")
      equipCon(lRows).eqTypeName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
      equipCon(lRows).eqMakeCode = gSaSc.SASDGetValue(rcode, "EQ_MAKE_CODE")
      equipCon(lRows).eqMakeName = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
      equipCon(lRows).eqModelCode = gSaSc.SASDGetValue(rcode, "EQ_MODEL_CODE")
      equipCon(lRows).eqModelName = gSaSc.SASDGetValue(rcode, "EQ_MODEL_NAME")
      equipCon(lRows).quanity = gSaSc.SASDGetValue(rcode, "QUANTITY")
      equipCon(lRows).COST = gSaSc.SASDGetValue(rcode, "COST")
      equipCon(lRows).supDonName = gSaSc.SASDGetValue(rcode, "SUP_DON_NAME")
      equipCon(lRows).supDonAddr = gSaSc.SASDGetValue(rcode, "SUP_DON_ADDR")
      equipCon(lRows).createName = gSaSc.SASDGetValue(rcode, "SIGN_CREATE_NAME")
      equipCon(lRows).createPos = gSaSc.SASDGetValue(rcode, "SIGN_CREATE_POS")
      equipCon(lRows).verifyName = gSaSc.SASDGetValue(rcode, "SIGN_VERIFY_NAME")
      equipCon(lRows).verifyPos = gSaSc.SASDGetValue(rcode, "SIGN_VERIFY_POS")
      
      
      EQ_COUNT = EQ_COUNT + 1
   
   If EQ_COUNT = 1 Then
      cmdNext.enabled = False
      cmdPrevious.enabled = False
   End If
   
   cmdPrevious.enabled = False
   FillDataF1281D
   LoadDataF1281D = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCon_no")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCon_no", gErrhandler.LastErrMsg
End Function



Private Sub FillData()
On Error GoTo ErrHandle
   Dim sCon_no As String
   Dim sTypeMoney As String
   Dim sOk As String
   Dim sTaxMonth As String

   If EQ_INDEX > EQ_COUNT Or EQ_INDEX < 0 Then GoTo BEFORE_EXIT
   
   'Output Data
   mEQ_CON_ID = equipCon(EQ_INDEX).conId
   
   txtCon_no.Text = equipCon(EQ_INDEX).conNo
   txtReceipt.Text = equipCon(EQ_INDEX).partReqNo
   '/* kam add part_request_date  28/6/2547
   If equipCon(EQ_INDEX).partReqDate <> "" Then
      mskDate(mCONST_REQUEST_DATE).Text = ThaiDate(equipCon(EQ_INDEX).partReqDate)
   End If
   '*/
   If equipCon(EQ_INDEX).receiptDate <> "" Then
      mskDate(mCONST_RECEIPT_DATE).Text = ThaiDate(equipCon(EQ_INDEX).receiptDate)
   End If
   
   Dim tmp As String
   tmp = equipCon(EQ_INDEX).docDate
   If equipCon(EQ_INDEX).docDate <> "" Then
       mskDate(mCONST_DOC_DATE).Text = ThaiDate(equipCon(EQ_INDEX).docDate)
   End If


   mEQ_MONEY_TYPE_CODE_OLD = equipCon(EQ_INDEX).eqMoneyTypeCode
   mEQ_MONEY_TYPE_NAME_OLD = equipCon(EQ_INDEX).eqMoneyTypeName
   cboType_Money.Text = equipCon(EQ_INDEX).eqMoneyTypeName

   mREF_TYPE_CODE_OLD = equipCon(EQ_INDEX).refTypeCode
   mREF_TYPE_NAME_OLD = equipCon(EQ_INDEX).refTypeName
   cboOk.Text = equipCon(EQ_INDEX).refTypeName

   sTaxMonth = equipCon(EQ_INDEX).taxmonth
   If IsNumeric(sTaxMonth) And val(sTaxMonth) > 0 And val(sTaxMonth) < 13 Then
      cboTax_Date.Text = LongMonthTH(equipCon(EQ_INDEX).taxmonth)     ' งวดภาษี
   Else
      cboTax_Date.Text = ""
   End If
   If (equipCon(EQ_INDEX).licenseDate) <> "" Then
      mskDate(mCONST_LICENSE_DATE).Text = ThaiDate(equipCon(EQ_INDEX).licenseDate)   ' วันที่จดทะเบียน
   End If
   mskDate(mCONST_WARRANTY_EFF_DATE).Text = ThaiDate(equipCon(EQ_INDEX).warrantyEffDate)   ' วันที่เริ่มการรับประกัน
   mskDate(mCONST_WARRANTY_EXP_DATE).Text = ThaiDate(equipCon(EQ_INDEX).warrantyExpDate)   ' วันที่สิ้นสุดการรับประกัน
   txtMeter.Text = equipCon(EQ_INDEX).warrantyMeter ' มิเตอร์สิ้นสุดการรับประกัน
   txtcountry.Text = equipCon(EQ_INDEX).pcCountry   ' ประเทศที่ผลิต

   txtEng_id.Text = equipCon(EQ_INDEX).EQTypeCode    ' รหัสเครื่องจักร
   mEQ_TYPE_CODE_OLD = txtEng_id.Text
   txtEng_name.Text = equipCon(EQ_INDEX).eqTypeName ' ชื่อเครื่องจักร
   mEQ_TYPE_NAME_OLD = txtEng_name.Text

   txtCap_id.Text = equipCon(EQ_INDEX).eqCapCode       ' รหัสสมรรถนะ
   mEQ_CAP_CODE_OLD = txtCap_id.Text
   txtCap_name.Text = equipCon(EQ_INDEX).eqCapName
   mEQ_CAP_NAME_OLD = txtCap_name.Text

   ' ชื่อสมรรถนะเครื่องจักร
   mEN_TYPE_CODE = equipCon(EQ_INDEX).enTypeCode
   cboType_oil.Text = equipCon(EQ_INDEX).enTypeCode    ' รหัสต้นกำลัง
   txtType_oil_name.Text = equipCon(EQ_INDEX).enTypeName   ' ชื่อเครื่องยนต์ต้นกำลัง
   mEN_TYPE_NAME = equipCon(EQ_INDEX).enTypeName


   txtMake_id.Text = equipCon(EQ_INDEX).eqMakeCode     ' รหัสยี่ห้อเครื่องจักร
   mEQ_MAKE_CODE_OLD = txtMake_id.Text
   txtMake_name.Text = equipCon(EQ_INDEX).eqMakeName    ' ชื่อยี่ห้อเครื่องจักร
   mEQ_MAKE_NAME_OLD = txtMake_name.Text

   txtModel_id.Text = equipCon(EQ_INDEX).eqModelCode     ' รหัสรุ่นเครื่องจักร
   mEQ_MODEL_CODE_OLD = txtModel_id.Text
   txtModel_name.Text = equipCon(EQ_INDEX).eqModelName   ' ชื่อรุ่นเครื่องจักร
   mEQ_MODEL_NAME_OLD = txtModel_name.Text


   txtMakeMotor_id.Text = equipCon(EQ_INDEX).enMakeCode   ' รหัสยี่ห้อเครื่องยนต์
   mEN_MAKE_CODE_OLD = txtMakeMotor_id.Text
   txtMakeMotor_name.Text = equipCon(EQ_INDEX).enMakeName  ' ชื่อยี่ห้อเครื่องยนต์
   mEN_MAKE_NAME_OLD = txtMakeMotor_name.Text

   txtModel_Motor.Text = equipCon(EQ_INDEX).enModel  ' รุ่นเครื่องยนต์
   txtColor.Text = equipCon(EQ_INDEX).color ' สีของเครื่องจักร
   txtEng_Count.Text = Format_Number(equipCon(EQ_INDEX).quanity, 0, True) ' จำนวนเครื่องจักร
   txtEng_Cost.Text = Format_Number(equipCon(EQ_INDEX).COST, 2, True) '' ราคาเครื่องจักรต่อคัน
   txtContractCost.Text = Format_Number(equipCon(EQ_INDEX).conCost, 2, True) '' ราคารวม
   txtYear_Product.Text = equipCon(EQ_INDEX).MFGYear ' ' ปีค.ศ.ที่ผลิต
   txtCar_Detail.Text = equipCon(EQ_INDEX).accessory '   ' อุปกรณ์ประจำเครื่องจักร

   txtVendor_name.Text = equipCon(EQ_INDEX).supDonName ' ชื่อผู้ขาย / บริจาค
   txtVendor_Add.Text = equipCon(EQ_INDEX).supDonAddr ' ที่อยู่ผู้ขาย / บริจาค
   txtDealer_name.Text = equipCon(EQ_INDEX).dealerName ' ชื่อตัวแทนจำหน่าย
   txtDealer_Add.Text = equipCon(EQ_INDEX).dealerAddr   ' ที่อยู่ตัวแทนจำหน่าย
   txtCar_Size(0).Text = Format_Number(equipCon(EQ_INDEX).dimWidth, 0, True)  '   ขนาดตัวเครื่องจักร กว้าง
   txtCar_Size(1).Text = Format_Number(equipCon(EQ_INDEX).dimLength, 0, True)  '  ขนาดตัวเครื่องจักร ยาว
   txtCar_Size(2).Text = Format_Number(equipCon(EQ_INDEX).dimHeight, 0, True)  '  ขนาดตัวเครื่องจักร สูง
   txtCar_Weigth.Text = Format_Number(equipCon(EQ_INDEX).weight, 2, True)   '   น้ำหนักเครื่องจักร (กก.)
   txtCar_w1.Text = Format_Number(equipCon(EQ_INDEX).playLoad, 2, True)       '   น้ำหนักบรรทุก (กก.)
   txtCar_Weigth_Sum.Text = Format_Number(equipCon(EQ_INDEX).grossWT, 2, True)  ' น้ำหนักรวม (กก.)

   mIMAGE_ID = equipCon(EQ_INDEX).imageId
   mIMAGE_ID_OLD = mIMAGE_ID
   mIMAGE_TYPE = equipCon(EQ_INDEX).imageType
   mIMAGE_TYPE_OLD = mIMAGE_TYPE

   txtCreateUser.Text = equipCon(EQ_INDEX).CreateUser   ' ผู้สร้าง
   txtCreateDate.Text = UserDateToThai(equipCon(EQ_INDEX).createDateTime)   ' วันที่สร้าง
   txtUpdateUser.Text = equipCon(EQ_INDEX).UpdateUser   ' ผู้ปรับปรุง
   txtUpdateDate.Text = UserDateToThai(equipCon(EQ_INDEX).updateDateTime)   ' วันที่ปรับปรุง

   txtTotalOrder.Text = equipCon(EQ_COUNT - 1).receiptOrder
   txtRecieptOrder.Text = equipCon(EQ_INDEX).receiptOrder
   txtHorsePower.Text = equipCon(EQ_INDEX).horsePower
   txtWarrantyMeter.Text = equipCon(EQ_INDEX).lubWarrantyMeter
   txtAfterServiceRemark.Text = equipCon(EQ_INDEX).afterServiceRemark
   txtWarrentyRemark.Text = equipCon(EQ_INDEX).warrantyRemark
   If equipCon(EQ_INDEX).lubWarrantyEffDate <> "" Then
      mskDate(mCONST_LUB_WARRANTY_EFF_DATE).Text = ThaiDate(equipCon(EQ_INDEX).lubWarrantyEffDate)
   End If
   
   If equipCon(EQ_INDEX).lubWarrantyExpDate <> "" Then
      mskDate(mCONST_LUB_WARRANTY_EXP_DATE).Text = ThaiDate(equipCon(EQ_INDEX).lubWarrantyEffDate)
   End If

   mREC_QTY = equipCon(EQ_INDEX).recQTY             ' จำนวนเครื่องจักรที่บันทึกไปแล้ว
   txtCapacity.Text = equipCon(EQ_INDEX).capacity
   txtREC_QTY.Text = equipCon(EQ_INDEX).recQTY
   
   cboCreateName.Text = equipCon(EQ_INDEX).createName
   txtCreatePos.Text = equipCon(EQ_INDEX).createPos
   cboVerifyName.Text = equipCon(EQ_INDEX).verifyName
   txtVeriFyPos.Text = equipCon(EQ_INDEX).verifyPos
   mF1281_D_ID = equipCon(EQ_INDEX).f1281DId
'     แก้ไข 3 / 11 / 59
   txtRent_id.Text = equipCon(EQ_INDEX).EQGroupCode
   txtRent_name.Text = equipCon(EQ_INDEX).EQGroupName

   ' รหัสอ้างอิงของประเภทเงิน
   txtOld.Text = equipCon(EQ_INDEX).ecoLifeMof          ' อายุการใช้งานกรมบัญชีกลาง
   txtOld_Doh.Text = equipCon(EQ_INDEX).ecoLifeIn     ' อายุการใช้งานกรมทางหลวง

   If mEQ_CON_ID <> "" Then
      cmdPrintEqCon.enabled = cBoolTag(cmdPrintEqCon.tag)
   Else
      cmdPrintEqCon.enabled = False
   End If
   
   chkCmdNextPrev
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "fillDate")
   Err.Raise gErrhandler.LastErrNo, "fillDate", gErrhandler.LastErrMsg
End Sub

Private Sub FillDataF1281D()
On Error GoTo ErrHandle
   Dim sCon_no As String
   Dim sTypeMoney As String
   Dim sOk As String
   Dim sTaxMonth As String

   If EQ_INDEX > EQ_COUNT Or EQ_INDEX < 0 Then GoTo BEFORE_EXIT
   
   'Output Data

   mF1281_D_ID = equipCon(EQ_INDEX).f1281DId
'   txtCon_no.Text = equipCon(EQ_INDEX).conNo
  If equipCon(EQ_INDEX).docDate <> "" Then
       mskDate(mCONST_DOC_DATE).Text = ThaiDate(equipCon(EQ_INDEX).docDate)
   End If
   If equipCon(EQ_INDEX).receiptDate <> "" Then
      mskDate(mCONST_RECEIPT_DATE).Text = ThaiDate(equipCon(EQ_INDEX).receiptDate)
   End If
   
   txtTotalOrder.Text = equipCon(EQ_COUNT - 1).receiptOrder
   txtRecieptOrder.Text = equipCon(EQ_INDEX).receiptOrder
   
   txtReceipt.Text = equipCon(EQ_INDEX).partReqNo
   If equipCon(EQ_INDEX).partReqDate <> "" Then
      mskDate(mCONST_REQUEST_DATE).Text = ThaiDate(equipCon(EQ_INDEX).partReqDate)
   End If

   mEQ_MONEY_TYPE_CODE_OLD = equipCon(EQ_INDEX).eqMoneyTypeCode
   mEQ_MONEY_TYPE_NAME_OLD = equipCon(EQ_INDEX).eqMoneyTypeName
   cboType_Money.Text = equipCon(EQ_INDEX).eqMoneyTypeName

   mREF_TYPE_CODE_OLD = equipCon(EQ_INDEX).refTypeCode
   mREF_TYPE_NAME_OLD = equipCon(EQ_INDEX).refTypeName
   cboOk.Text = equipCon(EQ_INDEX).refTypeName
  
   txtcountry.Text = equipCon(EQ_INDEX).pcCountry   ' ประเทศที่ผลิต
   txtEng_id.Text = equipCon(EQ_INDEX).EQTypeCode    ' รหัสเครื่องจักร
   mEQ_TYPE_CODE_OLD = txtEng_id.Text
   txtEng_name.Text = equipCon(EQ_INDEX).eqTypeName ' ชื่อเครื่องจักร
   mEQ_TYPE_NAME_OLD = txtEng_name.Text

   txtMake_id.Text = equipCon(EQ_INDEX).eqMakeCode     ' รหัสยี่ห้อเครื่องจักร
   mEQ_MAKE_CODE_OLD = txtMake_id.Text
   txtMake_name.Text = equipCon(EQ_INDEX).eqMakeName    ' ชื่อยี่ห้อเครื่องจักร
   mEQ_MAKE_NAME_OLD = txtMake_name.Text

   txtModel_id.Text = equipCon(EQ_INDEX).eqModelCode     ' รหัสรุ่นเครื่องจักร
   mEQ_MODEL_CODE_OLD = txtModel_id.Text
   txtModel_name.Text = equipCon(EQ_INDEX).eqModelName   ' ชื่อรุ่นเครื่องจักร
   mEQ_MODEL_NAME_OLD = txtModel_name.Text


   txtEng_Count.Text = equipCon(EQ_INDEX).quanity ' จำนวนเครื่องจักร
   txtEng_Cost.Text = Format_Number(equipCon(EQ_INDEX).COST, 2, True) '' ราคาเครื่องจักรต่อคัน
   txtContractCost.Text = Format_Number(val(equipCon(EQ_INDEX).quanity * equipCon(EQ_INDEX).COST), 2, True)
 
   txtVendor_name.Text = equipCon(EQ_INDEX).supDonName ' ชื่อผู้ขาย / บริจาค
   txtVendor_Add.Text = equipCon(EQ_INDEX).supDonAddr ' ที่อยู่ผู้ขาย / บริจาค

   txtCreateUser.Text = equipCon(EQ_INDEX).CreateUser   ' ผู้สร้าง
   txtCreateDate.Text = UserDateToThai(equipCon(EQ_INDEX).createDateTime)   ' วันที่สร้าง
   txtUpdateUser.Text = equipCon(EQ_INDEX).UpdateUser   ' ผู้ปรับปรุง
   txtUpdateDate.Text = UserDateToThai(equipCon(EQ_INDEX).updateDateTime)   ' วันที่ปรับปรุง

   
   
   cboCreateName.Text = equipCon(EQ_INDEX).createName
   txtCreatePos.Text = equipCon(EQ_INDEX).createPos
   cboVerifyName.Text = equipCon(EQ_INDEX).verifyName
   txtVeriFyPos.Text = equipCon(EQ_INDEX).verifyPos
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "fillDate")
   Err.Raise gErrhandler.LastErrNo, "fillDate", gErrhandler.LastErrMsg
End Sub
Private Sub SetButtonNonEdit()
On Error GoTo ErrHandle

Dim val As Boolean
   
   If mREC_QTY > 0 Then
      val = False
   Else
      val = True And iMode = edit
   End If

   mskDate(mCONST_RECEIPT_DATE).enabled = val: cmdDate(mCONST_RECEIPT_DATE).enabled = val
   cboType_Money.enabled = val
   mskDate(mCONST_LICENSE_DATE).enabled = val: cmdDate(mCONST_LICENSE_DATE).enabled = val
   txtEng_id.Locked = Not val: cmdEng_id.enabled = val
   txtCap_id.Locked = Not val: cmdCap_id.enabled = val
   txtRent_id.Locked = Not val: cmdRent.enabled = val
   cboType_oil.enabled = val
   txtMake_id.Locked = Not val: cmdMake_id.enabled = val
   txtEng_Count.Locked = Not val
   lblREC_QTY.Visible = Not val
   lblREC_QTY2.Visible = Not val
   txtREC_QTY.Visible = Not val
   txtREC_QTY.Text = Trim$(mREC_QTY)
   txtREC_QTY.Locked = Not val
   txtEng_Cost.Locked = Not val
'   txtOld_Doh.Locked = Not val
   txtContractCost.Locked = Not val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonNonEdit")
   Err.Raise gErrhandler.LastErrNo, "SetButtonNonEdit", gErrhandler.LastErrMsg
End Sub
Private Sub SetButtonF1281D()
On Error GoTo ErrHandle

Dim val As Boolean
   
   If mF1281_D_ID = "" Then
      If mREC_QTY > 0 And mREC_QTY <> "" Then
        val = True
      Else
        val = False
      End If
   Else
      val = True
   End If
    
   txtReceipt.Locked = val
   mskDate(5).enabled = Not val
   cmdDate(5).enabled = Not val
   cboType_Money.enabled = Not val
   cboOk.enabled = Not val
   txtEng_Count.Locked = val
   txtEng_Cost.Locked = val
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonF1281D")
   Err.Raise gErrhandler.LastErrNo, "SetButtonF1281D", gErrhandler.LastErrMsg
End Sub
Private Function LoadDataType_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData(1) As String
Dim i As Long
   LoadDataType_id = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbCritical, "Error")
      GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstEngineType", pSASD, 60)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstEngineType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstEngineType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSaSc, rcode, "ROWS")
   Rowcount = val(sData)
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   cboType_oil.Clear
   ReDim mAcboTypeOld_name(Rowcount - 1) As String
   For i = 0 To Rowcount - 1
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "EN_TYPE_CODE", i)
      pData(1) = SASDGetValue_Array(gSaSc, rcode, "EN_TYPE_NAME", i)
      Call cboType_oil.AddItem(pData(0), i)
      mAcboTypeOld_name(i) = pData(1)
   Next i

   LoadDataType_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataType_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataType_id", gErrhandler.LastErrMsg
End Function
Private Function LoadCboTypeMoney() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData(1) As String
Dim lCnt As Long
Dim i As Long

   LoadCboTypeMoney = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT


   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstEquipMoneyType", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstEquipMoneyType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstEquipMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "ROWS")

   Rowcount = val(sData)
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   cboType_Money.Clear
   ReDim mAcboTypeMoney(Rowcount - 1, 2) As String
   For i = 0 To Rowcount - 1
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "EQ_MONEY_TYPE_CODE", i)
      pData(1) = SASDGetValue_Array(gSaSc, rcode, "EQ_MONEY_TYPE_NAME", i)
      mAcboTypeMoney(i, 0) = pData(0)
      mAcboTypeMoney(i, 1) = pData(1)
      Call cboType_Money.AddItem(pData(1), i)
   Next i

   LoadCboTypeMoney = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboTypeMoney")
   Err.Raise gErrhandler.LastErrNo, "LoadCboTypeMoney", gErrhandler.LastErrMsg
End Function
Private Function LoadCboOK() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData(1) As String
Dim i As Long

   LoadCboOK = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", "N") Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetRefType", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetRefType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetRefType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   cboOk.Clear
   ReDim mAcboOk(Rowcount - 1, 1) As String
   For i = 0 To Rowcount - 1
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "REF_TYPE_CODE", i)
      pData(1) = SASDGetValue_Array(gSaSc, rcode, "REF_TYPE_NAME", i)
      Call cboOk.AddItem(pData(1), i)
      mAcboOk(i, 0) = pData(0)
      mAcboOk(i, 1) = pData(1)
   Next i



   LoadCboOK = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboOK")
   Err.Raise gErrhandler.LastErrNo, "LoadCboOK", gErrhandler.LastErrMsg
End Function
Private Function CheckcboMoneyintoText(ByRef sData As String, Optional isRequest As Boolean = True) As String
On Error GoTo ErrHandle
Dim i As Long

   If cboType_Money.ListCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   If isRequest Then
      For i = 0 To UBound(mAcboTypeMoney)
         If mAcboTypeMoney(i, 1) = sData Then
            CheckcboMoneyintoText = mAcboTypeMoney(i, 1)
            cboType_Money.listindex = i
            mEQ_MONEY_TYPE_NAME_OLD = ""
            GoTo BEFORE_EXIT
         End If
      Next i
      CheckcboMoneyintoText = sData
      mEQ_MONEY_TYPE_NAME_OLD = sData
      cboType_Money.listindex = -1
   Else
      CheckcboMoneyintoText = mAcboTypeMoney(sData, 0)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckcboMoneyintoText")
   Err.Raise gErrhandler.LastErrNo, "CheckcboMoneyintoText", gErrhandler.LastErrMsg
End Function

Private Function CheckCboOkintoText(ByRef sData As String, Optional isRequest As Boolean = True) As String
On Error GoTo ErrHandle
Dim i As Long

   If cboOk.ListCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   If isRequest Then
      For i = 0 To UBound(mAcboOk)
         If mAcboOk(i, 1) = sData Then
            CheckCboOkintoText = mAcboOk(i, 1)
            cboOk.listindex = i
            mREF_TYPE_NAME_OLD = ""
            GoTo BEFORE_EXIT
         End If
      Next i
      CheckCboOkintoText = sData
      mREF_TYPE_NAME_OLD = sData
      cboOk.listindex = -1
   Else
      CheckCboOkintoText = mAcboOk(sData, 0)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckcboMoneyintoText")
   Err.Raise gErrhandler.LastErrNo, "CheckcboMoneyintoText", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sDateFrom As String
Dim sDateTo As String
Dim i As Long
Dim cls As clsValidateCboOfficer
   ValidateData = False
   
   If Trim$(txtCon_no.Text) = "" Then 'สัญญา/หนังสืออนุมัติ
      Call GetResMsg(0, GetMsg(Missing_Data, Label10.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCon_no.enabled Then txtCon_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(mCONST_DOC_DATE).Text, True, , Label29.Caption, , True) Then
      mLock.UnlockUI
      If mskDate(mCONST_DOC_DATE).enabled Then mskDate(mCONST_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtReceipt.Text) <> "" Then   'ใบเบิก
      If mskDate(mCONST_REQUEST_DATE).Text = gConstMskDate Then

      Else
         If Not Validate_Date(mskDate(mCONST_REQUEST_DATE).Text, True, , "วันที่", , False) Then
         mLock.UnlockUI
         If mskDate(mCONST_REQUEST_DATE).enabled Then mskDate(mCONST_REQUEST_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      End If
   Else
      If Not Validate_Date(mskDate(mCONST_REQUEST_DATE).Text, False, , Label31.Caption, , False) Then
         mLock.UnlockUI
         txtReceipt.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   'วันคณะกรรมการตรวจนับ
   If Not Validate_Date(mskDate(mCONST_RECEIPT_DATE).Text, True, , Label36.Caption, , True) Then
      mLock.UnlockUI
      If mskDate(mCONST_RECEIPT_DATE).enabled Then mskDate(mCONST_RECEIPT_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRecieptOrder.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label46.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRecieptOrder.enabled Then txtRecieptOrder.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(mCONST_DOC_DATE).Text, mskDate(mCONST_RECEIPT_DATE).Text, "ลงวันที่", "วันที่คณะกรรมการตรวจรับ", False) Then
      mLock.UnlockUI
      If mskDate(mCONST_DOC_DATE).enabled Then mskDate(mCONST_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(mCONST_REQUEST_DATE).Text, False, , "วันที่ใบเบิก") Then
      mLock.UnlockUI
      If mskDate(mCONST_REQUEST_DATE).enabled Then mskDate(mCONST_REQUEST_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboType_Money.listindex = -1 And Trim$(cboType_Money.Text) = "" Then      'ประเภทเงิน
      Call GetResMsg(0, GetMsg(Missing_Data, Label13.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboType_Money.enabled Then cboType_Money.SetFocus
      GoTo BEFORE_EXIT
   End If

   For i = 0 To cboType_Money.ListCount
      If cboType_Money.List(i) = cboType_Money.Text Then
         cboType_Money.listindex = i
         Exit For
      End If
   Next i

   If Trim$(cboType_Money.Text) <> Trim$(mEQ_MONEY_TYPE_NAME_OLD) Then
      If cboType_Money.listindex = -1 And Trim$(cboType_Money.Text) <> "" Then      'ประเภทเงิน
         Call GetResMsg(0, GetMsg(Invalid_Data, Label13.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboType_Money.enabled Then cboType_Money.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If cboOk.listindex = -1 And Trim$(cboOk.Text) = "" Then    'วิธีการได้มา
      Call GetResMsg(0, GetMsg(Missing_Data, Label14.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboOk.enabled Then cboOk.SetFocus
      GoTo BEFORE_EXIT
   End If

   For i = 0 To cboOk.ListCount
      If cboOk.List(i) = cboOk.Text Then
         cboOk.listindex = i
         Exit For
      End If
   Next i

   If Trim$(cboOk.Text) <> Trim$(mREF_TYPE_NAME_OLD) Then
      If cboOk.listindex = -1 And Trim$(cboOk.Text) <> "" Then    'วิธีการได้มา
         Call GetResMsg(0, GetMsg(Invalid_Data, Label14.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboOk.enabled Then cboOk.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(cboTax_Date.Text) <> "" Then
      For i = 0 To cboTax_Date.ListCount
         If cboTax_Date.List(i) = cboTax_Date.Text Then
            cboTax_Date.listindex = i
            Exit For
         End If
      Next i

      If cboTax_Date.listindex = -1 And Trim$(cboTax_Date.Text) <> "" Then                'งวดภาษี
         Call GetResMsg(0, GetMsg(Invalid_Data, Label30.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboTax_Date.enabled Then cboTax_Date.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   'วันจดทะเบียน
   If Not Validate_Date(mskDate(mCONST_LICENSE_DATE).Text, False, , Label6.Caption) Then
      mLock.UnlockUI
      If mskDate(mCONST_LICENSE_DATE).enabled Then mskDate(mCONST_LICENSE_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtMeter.Text) = "" Then 'มิเตอร์หมดประกัน
      Call GetResMsg(0, GetMsg(Missing_Data, Label32.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMeter.enabled Then txtMeter.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(txtMeter.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label32.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtMeter.enabled Then txtMeter.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   'ระยะรับประกัน
   If Not Validate_Date(mskDate(mCONST_WARRANTY_EFF_DATE).Text, True, , Label11.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(mCONST_WARRANTY_EFF_DATE).enabled Then mskDate(mCONST_WARRANTY_EFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(mCONST_WARRANTY_EFF_DATE).Text, , , Label11.Caption, True, False) Then
      mLock.UnlockUI
      If mskDate(mCONST_WARRANTY_EFF_DATE).enabled Then mskDate(mCONST_WARRANTY_EFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   'ระยะหมดประกัน
   If Not Validate_Date(mskDate(mCONST_WARRANTY_EXP_DATE).Text, True, , "ระยะรับประกันถึง", , False) Then
      mLock.UnlockUI
      If mskDate(mCONST_WARRANTY_EXP_DATE).enabled Then mskDate(mCONST_WARRANTY_EXP_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(mCONST_WARRANTY_EXP_DATE).Text, , , "ระยะรับประกันถึง", True, False) Then
      mLock.UnlockUI
      If mskDate(mCONST_WARRANTY_EXP_DATE).enabled Then mskDate(mCONST_WARRANTY_EXP_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateDateFromTo(mskDate(mCONST_WARRANTY_EFF_DATE).Text, mskDate(mCONST_WARRANTY_EXP_DATE).Text, "ระยะรับประกัน", " ระยะรับประกัน (ถึง)", False) Then
      mLock.UnlockUI
      If mskDate(mCONST_WARRANTY_EFF_DATE).enabled Then mskDate(mCONST_WARRANTY_EFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(mCONST_LUB_WARRANTY_EFF_DATE).Text, mskDate(mCONST_LUB_WARRANTY_EXP_DATE).Text, "ระยะเวลาบริการหล่อลื่น", " ระยะเวลาบริการหล่อลื่น (ถึง)", False) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(2)
      If mskDate(mCONST_LUB_WARRANTY_EFF_DATE).enabled Then mskDate(mCONST_LUB_WARRANTY_EFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtcountry.Text) = "" Then 'ประเทศที่ผลิต
      Call GetResMsg(0, GetMsg(Missing_Data, Label20.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtcountry.enabled Then txtcountry.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateEng_id Then GoTo BEFORE_EXIT    'รหัสเครื่องจักร
   If Not ValidateCap_id Then GoTo BEFORE_EXIT   'รหัสสมรรถนะ

   If cboType_oil.listindex = -1 And Trim$(cboType_oil.Text) = "" Then     'รหัสต้นกำลัง
      Call GetResMsg(0, GetMsg(Missing_Data, Label8.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboType_oil.enabled Then cboType_oil.SetFocus
      GoTo BEFORE_EXIT
   End If

   For i = 0 To cboType_oil.ListCount
      If cboType_oil.List(i) = cboType_oil.Text Then
         cboType_oil.listindex = i
         Exit For
      End If
   Next i

   If cboType_oil.Text <> mEN_TYPE_CODE Then
      If cboType_oil.listindex = -1 And Trim$(cboType_oil.Text) <> "" Then     'รหัสต้นกำลัง
         Call GetResMsg(0, GetMsg(Invalid_Data, Label8.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboType_oil.enabled Then cboType_oil.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not ValidateMake_id Then GoTo BEFORE_EXIT 'ยึ่ห้อเครื่องจักร
   If Not ValidateModel_id Then GoTo BEFORE_EXIT 'รุ่นเครื่องจักร
   If Not ValidateMark_Moter_id Then GoTo BEFORE_EXIT 'รุ่นเครื่องยนต์
      
   If Trim$(txtModel_Motor.Text) = "" Then 'รุ่นเครื่องยนต์
      Call GetResMsg(0, GetMsg(Missing_Data, Label4.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtModel_Motor.enabled Then txtModel_Motor.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtRent_id.Text) = "" Then '   กลุ่มเครื่องจักรกล
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRent_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtRent_id.Text) <> "" And Trim$(txtRent_name.Text) = "" Then
        Dim RgName As String
        Dim sDoh As String
        Dim sMOF As String
        
        If Not LoadDataRent_id(txtEng_id.Text, txtRent_id.Text, lblRentGroup.Caption, RgName, sDoh, sMOF) Then
           mLock.UnlockUI: If txtRent_id.enabled Then txtRent_id.SetFocus
           GoTo BEFORE_EXIT
        End If
        txtRent_name.Text = RgName
        txtOld_Doh.Text = sDoh
        txtOld.Text = sMOF
   End If
   
   If Trim$(txtColor.Text) = "" Then 'สี
      Call GetResMsg(0, GetMsg(Missing_Data, Label19.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtColor.enabled Then txtColor.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtEng_Count.Text) = "" Then 'จำนวนเครื่องจักร
      Call GetResMsg(0, GetMsg(Missing_Data, Label17.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEng_Count.enabled Then txtEng_Count.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtEng_Count.Text) <> "" Then 'จำนวนเครื่องจักร
      If Not IsNumeric(txtEng_Count.Text) Or Len(txtEng_Count.Text) > 6 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label17.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEng_Count.enabled Then txtEng_Count.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtEng_Cost.Text) = "" Then 'ราคาเครื่องจักร
      Call GetResMsg(0, GetMsg(Missing_Data, Label24.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEng_Cost.enabled Then txtEng_Cost.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtEng_Cost.Text) <> "" Then
      If Not CheckNumberFloating(txtEng_Cost.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label24.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEng_Cost.enabled Then txtEng_Cost.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtContractCost.Text) = "" Then 'ราคารวมเครื่องจักร
      Call GetResMsg(0, GetMsg(Missing_Data, lblContractCost.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtContractCost.enabled Then txtContractCost.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtContractCost.Text) <> "" Then
      If Not CheckNumberFloating(txtContractCost.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblContractCost.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtContractCost.enabled Then txtContractCost.SetFocus
         GoTo BEFORE_EXIT
      End If
         
   If Trim$(txtOld.Text) = "" Then 'อายุการใช้งานกรมบัญชีกลาง
      Call GetResMsg(0, GetMsg(Missing_Data, Label28.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOld.enabled Then txtOld.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(txtOld.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label28.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtOld.enabled Then txtOld.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtOld_Doh.Text) = "" Then 'อายุการใช้งานกรมทางหลวง
      Call GetResMsg(0, GetMsg(Missing_Data, Label27.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOld_Doh.enabled Then txtOld_Doh.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(txtOld_Doh.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label27.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtOld_Doh.enabled Then txtOld_Doh.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
      Dim dCost As Double
      Dim dConCost As Double
      Dim nCount As Integer
      
'      If mREC_QTY = 0 Or mREC_QTY = "" Then
'         nCount = val(Trim$(txtEng_Count.Text))
'         dCost = CDbl(val(Trim$(Replace(txtEng_Cost.Text, ",", ""))))
'         dCost = dCost * nCount
'         dConCost = CDbl(val(Trim$(Replace(txtContractCost.Text, ",", ""))))
'         If dCost <> dConCost Then
'            If dConCost > (dCost + 1) Or dConCost < (dCost - 1) Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, lblContractCost.Caption, " " & lblContractCost.Caption & "  ต้องมีผลต่างกับ " & Label24.Caption & " คูณกับ " & Label17.Caption & " ไม่เกิน 1 บาท"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               mLock.UnlockUI
'               If txtContractCost.enabled Then txtContractCost.SetFocus
'               GoTo BEFORE_EXIT
'            End If
'         End If
'      End If
   End If
   
   Dim dTotal As Double
   nCount = CDbl(val(Trim$(Replace(txtEng_Count.Text, ",", ""))))
   dCost = CDbl(val(Trim$(Replace(txtEng_Cost.Text, ",", ""))))
   dCost = dCost * nCount
   dTotal = val(Unformat_Money(txtContractCost.Text))
   If dTotal < dCost Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblContractCost.Caption & " ต้องมากกว่าหรือเท่ากับ ผลคูณของจำนวนกับราคาเครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtContractCost.enabled Then txtContractCost.SetFocus
      GoTo BEFORE_EXIT
   End If

    If Trim$(txtYear_Product.Text) = "" Then 'ปี
      Call GetResMsg(0, GetMsg(Missing_Data, Label23.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear_Product.enabled Then txtYear_Product.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtYear_Product.Text) Or Len(txtYear_Product.Text) <> 4 Or val(txtYear_Product.Text) > 2400 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label23.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear_Product.enabled Then txtYear_Product.SetFocus
      GoTo BEFORE_EXIT
   End If

   If val(Mid$(gCurrentDateTime, 1, 4)) < val(txtYear_Product.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label23.Caption, " [ต้องไม่เกินปีปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear_Product.enabled Then txtYear_Product.SetFocus
      GoTo BEFORE_EXIT
   End If


   If Trim$(txtCar_Weigth.Text) <> "" Then
      If Not CheckNumberFloating(txtCar_Weigth.Text, gConstFormat_9Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label45.Caption, " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         If txtCar_Weigth.enabled Then txtCar_Weigth.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtCar_w1.Text) <> "" Then
      If Not CheckNumberFloating(txtCar_w1.Text, gConstFormat_9Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label43.Caption, " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         If txtCar_w1.enabled Then txtCar_w1.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtCar_Weigth_Sum.Text) <> "" Then
      If Not CheckNumberFloating(txtCar_Weigth_Sum.Text, gConstFormat_9Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label42.Caption, " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         If txtCar_Weigth_Sum.enabled Then txtCar_Weigth_Sum.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Set cls = New clsValidateCboOfficer
   
   If Not cls.AddCombo(cboCreateName, True) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(3)
      cboCreateName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.AddCombo(cboVerifyName, True) Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(3)
      cboVerifyName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.Validate Then
      mLock.UnlockUI
      Call stbDetail.Click_Tab(3)
      If cboCreateName.enabled Then cboCreateName.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pMsg As String
UpdateData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_UpdVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode, , pMsg) Then
      If pMsg <> "" Then
         mLock.UnlockUI
         If InStr(pMsg, "EQ_CON_NO") > 0 Then
            If txtCon_no.enabled Then txtCon_no.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
InsertData = False

   pSASD = gSaSc.SASDAlloc

   If Not Input_AddVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_InsEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")

   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_CON_NO") > 0 Then
         If txtCon_no.enabled Then txtCon_no.SetFocus
      End If
   End If

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mEQ_CON_ID = SASDGetValue(gSaSc, rcode, "EQ_CON_ID") ' รหัสสัญญา / หนังสืออนุมัติ

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function Input_AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sEQ_CON_NO As String: Dim sPART_REQUEST_NO As String: Dim sRECEIPT_DATES As String
Dim sBUDGET_EQUIP_TYPE As String: Dim sEQ_MONEY_TYPE_CODE As String: Dim sREF_TYPE_CODE As String
Dim sECO_LIFE_MOF As String: Dim sECO_LIFE_DOH As String: Dim sTAX_MONTH As String
Dim sLICENSE_DATE As String: Dim sWARRANTY_EFF_DATE As String: Dim sWARRANTY_EXP_DATE As String
Dim sWARRANTY_METER As String: Dim sPC_COUNTRY As String: Dim sEQ_TYPE_CODE As String
Dim sEQ_MAKE_CODE As String: Dim sEQ_CAP_CODE As String: Dim sEN_TYPE_CODE As String
Dim sEQ_MODEL_CODE As String: Dim sEN_MAKE_CODE As String: Dim sEN_MODEL As String
Dim sCOLOR As String: Dim sQUANTITY As String: Dim sREC_QTY As String
Dim sCOST As String: Dim sCON_COST As String: Dim sMFG_YEAR As String: Dim sACCESSORY As String
Dim sSUP_DON_NAME As String: Dim sSUP_DON_ADDR As String: Dim sDEALER_NAME As String
Dim sDEALER_ADDR As String: Dim sDIM_WIDTH As String: Dim sDIM_LENGTH As String
Dim sDIM_HEIGHT As String: Dim sWEIGHT As String: Dim sPLAY_LOAD As String
Dim sGROSS_WT As String: Dim sIMAGE_ID As String: Dim sIMAGE_TYPE As String
Dim sDOC_DATE As String:: Dim sPART_REQUEST_DATE As String
Dim sRECEIPT_ORDER As String: Dim sHORSE_POWER As String
Dim sLUB_WARRANTY_EFF_DATE As String: Dim sLUB_WARRANTY_EXP_DATE As String
Dim sLUB_WARRANTY_METER As String: Dim sAFTER_SERVICE_REMARK As String
Dim sWARRANTY_REMARK As String: Dim sCAPACITY As String
Dim sVerifyName As String: Dim sVerifyPos As String
Dim sCreateName As String: Dim sCreatePos As String
Dim sF1281_D_ID As String
'แก้ไข 1 / 11 / 59
Dim sEqGroupCode As String


   Input_AddVarData = False
   
   sVerifyName = cboVerifyName.Text
   sVerifyPos = txtVeriFyPos.Text
   
   sCreateName = cboCreateName.Text
   sCreatePos = txtCreatePos.Text
   
   sEQ_CON_NO = Trim$(txtCon_no.Text)           'เลขที่สัญญา/หนังสืออนุมัติ
   sF1281_D_ID = mF1281_D_ID 'รหัสอ้างอิงรายละเอียดการตรวจรับ
   sPART_REQUEST_NO = Trim$(txtReceipt.Text)     'เลขที่ใบเบิก
   If mskDate(mCONST_REQUEST_DATE).Text <> gConstMskDate Then
      sPART_REQUEST_DATE = DateDMY2YMD(mskDate(mCONST_REQUEST_DATE).Text)
   End If
   sRECEIPT_DATES = DateDMY2YMD(mskDate(mCONST_RECEIPT_DATE).Text) 'วันที่ตรวจรับ
   sDOC_DATE = DateDMY2YMD(mskDate(mCONST_DOC_DATE).Text) 'ลงวันที่

   If cboType_Money.listindex = -1 Then  'รหัสอ้างอิงของประเภทเงิน
      sEQ_MONEY_TYPE_CODE = mEQ_MONEY_TYPE_CODE_OLD
   Else
      sEQ_MONEY_TYPE_CODE = CheckcboMoneyintoText(cboType_Money.listindex, False)
   End If
   If cboOk.listindex = -1 Then  'รหัสวิธีการได้มา
      sREF_TYPE_CODE = mREF_TYPE_CODE_OLD
   Else
      sREF_TYPE_CODE = CheckCboOkintoText(cboOk.listindex, False)
   End If

'   sEQ_MONEY_TYPE_CODE = CheckcboMoneyintoText(cboType_Money.ListIndex, False)   'รหัสอ้างอิงของประเภทเงิน
'   sREF_TYPE_CODE = CheckCboOkintoText(cboOk.ListIndex, False) 'รหัสวิธีการได้มา

   sECO_LIFE_MOF = Trim$(txtOld.Text)           'อายุการใช้งานกรมบัญชีกลาง
   sECO_LIFE_DOH = Trim$(txtOld_Doh.Text)      'อายุการใช้งานกรมทางหลวง
   sTAX_MONTH = CThaiLongToMonthNumber(cboTax_Date.Text) 'งวดภาษี
   sLICENSE_DATE = ""
   If mskDate(mCONST_LICENSE_DATE).Text <> gConstMskDate Then sLICENSE_DATE = DateDMY2YMD(mskDate(mCONST_LICENSE_DATE).Text)           'วันที่จดทะเบียน
   sWARRANTY_EFF_DATE = DateDMY2YMD(mskDate(mCONST_WARRANTY_EFF_DATE).Text)     'วันที่เริ่มการรับประกัน
   sWARRANTY_EXP_DATE = DateDMY2YMD(mskDate(mCONST_WARRANTY_EXP_DATE).Text)     'วันที่สิ้นสุดการรับประกัน
   sWARRANTY_METER = Trim$(txtMeter.Text)                'มิเตอร์สิ้นสุดการรับประกัน
   sPC_COUNTRY = Trim$(txtcountry.Text)                  'ประเทศที่ผลิต
   sEQ_TYPE_CODE = Trim$(txtEng_id.Text)                 'รหัสเครื่องจักร
   sEQ_CAP_CODE = Trim$(txtCap_id.Text)                  'รหัสสมรรถนะ
   sEN_TYPE_CODE = Trim$(cboType_oil.Text) 'รหัสต้นกำลัง
   sEQ_MAKE_CODE = Trim$(txtMake_id.Text)       'รหัสยี่ห้อเครื่องจักร
   sEQ_MODEL_CODE = Trim$(txtModel_id.Text)     'รหัสรุ่นเครื่องจักร
   sEN_MAKE_CODE = Trim$(txtMakeMotor_id.Text)  'รหัสยี่ห้อเครื่องยนต์
   sEN_MODEL = Trim$(txtModel_Motor.Text)       'รุ่นเครื่องยนต์
   sCOLOR = Trim$(txtColor.Text)                'สีของเครื่องจักร
   sQUANTITY = Format_Number(Trim$(txtEng_Count.Text), 0, False)        'จำนวนเครื่องจักร
   sREC_QTY = "0"                               'จำนวนเครื่องจักรที่บันทึกไปแล้ว
   sCOST = Format_Number(Trim$(txtEng_Cost.Text), 2, False)          'ราคาเครื่องจักรต่อคัน
   sCON_COST = Format_Number(Trim$(txtContractCost.Text), 2, False)       'ราคารวม
   sMFG_YEAR = Trim$(txtYear_Product.Text)      'ปีค.ศ.ที่ผลิต
   sACCESSORY = Trim$(txtCar_Detail.Text)       'อุปกรณ์ประจำเครื่องจักร
   sSUP_DON_NAME = Trim$(txtVendor_name.Text)   'ชื่อผู้ขาย / บริจาค
   sSUP_DON_ADDR = Trim$(txtVendor_Add.Text)    'ที่อยู่ผู้ขาย / บริจาค
   sDEALER_NAME = Trim$(txtDealer_name.Text)     'ชื่อตัวแทนจำหน่าย
   sDEALER_ADDR = Trim$(txtDealer_Add.Text)     'ที่อยู่ตัวแทนจำหน่าย

   sDIM_WIDTH = Trim$(txtCar_Size(0).Text)      'ขนาดตัวเครื่องจักร กว้าง
   sDIM_LENGTH = Trim$(txtCar_Size(1).Text)   'ขนาดตัวเครื่องจักร ยาว
   sDIM_HEIGHT = Trim$(txtCar_Size(2).Text)    'ขนาดตัวเครื่องจักร สูง
   sWEIGHT = Format_Number(Trim$(txtCar_Weigth.Text), 2, False)        'น้ำหนักเครื่องจักร (กก.)
   sPLAY_LOAD = Format_Number(Trim$(txtCar_w1.Text), 2, False)          'น้ำหนักบรรทุก (กก.)
   sGROSS_WT = Format_Number(Trim$(txtCar_Weigth_Sum.Text), 2, False)   'น้ำหนักรวม (กก.)

   sEqGroupCode = Trim$(txtRent_id.Text)

   sIMAGE_ID = mIMAGE_ID
   sIMAGE_TYPE = mIMAGE_TYPE


   sRECEIPT_ORDER = Trim$(txtRecieptOrder.Text)
   sHORSE_POWER = Trim$(txtHorsePower.Text)
   sLUB_WARRANTY_METER = Trim$(txtWarrantyMeter.Text)
   sAFTER_SERVICE_REMARK = Trim$(txtAfterServiceRemark.Text)
   sWARRANTY_REMARK = Trim$(txtWarrentyRemark.Text)
   
   If mskDate(mCONST_LUB_WARRANTY_EFF_DATE).Text <> gConstMskDate Then
      sLUB_WARRANTY_EFF_DATE = DateDMY2YMD(mskDate(mCONST_LUB_WARRANTY_EFF_DATE).Text)
   Else
      sLUB_WARRANTY_EFF_DATE = ""
   End If
   
   If mskDate(mCONST_LUB_WARRANTY_EXP_DATE).Text <> gConstMskDate Then
      sLUB_WARRANTY_EXP_DATE = DateDMY2YMD(mskDate(mCONST_LUB_WARRANTY_EXP_DATE).Text)
   Else
      sLUB_WARRANTY_EXP_DATE = ""
   End If
   
   sCAPACITY = Trim$(txtCapacity.Text)


'M
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_VERIFY_NAME", sVerifyName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_VERIFY_POS", sVerifyPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_CREATE_NAME", sCreateName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_CREATE_POS", sCreatePos) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_ORDER", sRECEIPT_ORDER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HORSE_POWER", sHORSE_POWER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LUB_WARRANTY_EFF_DATE", sLUB_WARRANTY_EFF_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LUB_WARRANTY_EXP_DATE", sLUB_WARRANTY_EXP_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LUB_WARRANTY_METER", sLUB_WARRANTY_METER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AFTER_SERVICE_REMARK", sAFTER_SERVICE_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WARRANTY_REMARK", sWARRANTY_REMARK) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", sEQ_CON_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_REQUEST_NO", sPART_REQUEST_NO) Then GoTo BEFORE_EXIT
   If sPART_REQUEST_DATE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PART_REQUEST_DATE", sPART_REQUEST_DATE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE", sRECEIPT_DATES) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MONEY_TYPE_CODE", sEQ_MONEY_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_TYPE_CODE", sREF_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_MOF", sECO_LIFE_MOF) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_IN", sECO_LIFE_DOH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TAX_MONTH", sTAX_MONTH) Then GoTo BEFORE_EXIT
   If Trim$(sLICENSE_DATE) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "LICENSE_DATE", sLICENSE_DATE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "WARRANTY_EFF_DATE", sWARRANTY_EFF_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WARRANTY_EXP_DATE", sWARRANTY_EXP_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WARRANTY_METER", sWARRANTY_METER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PC_COUNTRY", sPC_COUNTRY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sEQ_MAKE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_TYPE_CODE", sEN_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_CODE", sEQ_MODEL_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MAKE_CODE", sEN_MAKE_CODE) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EN_MODEL", sEN_MODEL) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COLOR", sCOLOR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "QUANTITY", sQUANTITY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_QTY", sREC_QTY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COST", sCOST) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CON_COST", sCON_COST) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MFG_YEAR", sMFG_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_GROUP_CODE", sEqGroupCode) Then GoTo BEFORE_EXIT
   
'O
   If Not SASDAddVar(gSaSc, pSASD, "ACCESSORY", sACCESSORY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUP_DON_NAME", sSUP_DON_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUP_DON_ADDR", sSUP_DON_ADDR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEALER_NAME", sDEALER_NAME) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DEALER_ADDR", sDEALER_ADDR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIM_WIDTH", sDIM_WIDTH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIM_LENGTH", sDIM_LENGTH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIM_HEIGHT", sDIM_HEIGHT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WEIGHT", sWEIGHT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PLAY_LOAD", sPLAY_LOAD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GROSS_WT", sGROSS_WT) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "IMAGE_ID", sIMAGE_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "IMAGE_TYPE", sIMAGE_TYPE) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", org_center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CAPACITY", sCAPACITY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F1281_D_ID", sF1281_D_ID) Then GoTo BEFORE_EXIT

  
   Input_AddVarData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_AddVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_AddVarData", gErrhandler.LastErrMsg
End Function

Private Function Input_UpdVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sEQ_CON_NO As String: Dim sPART_REQUEST_NO As String: Dim sRECEIPT_DATES As String
Dim sBUDGET_EQUIP_TYPE As String: Dim sEQ_MONEY_TYPE_CODE As String: Dim sREF_TYPE_CODE As String
Dim sECO_LIFE_MOF As String: Dim sECO_LIFE_DOH As String: Dim sTAX_MONTH As String
Dim sLICENSE_DATE As String: Dim sWARRANTY_EFF_DATE As String: Dim sWARRANTY_EXP_DATE As String
Dim sWARRANTY_METER As String: Dim sPC_COUNTRY As String: Dim sEQ_TYPE_CODE As String
Dim sEQ_MAKE_CODE As String: Dim sEQ_CAP_CODE As String: Dim sEN_TYPE_CODE As String
Dim sEQ_MODEL_CODE As String: Dim sEN_MAKE_CODE As String: Dim sEN_MODEL As String
Dim sCOLOR As String: Dim sQUANTITY As String: Dim sREC_QTY As String
Dim sCOST As String: Dim sCON_COST As String: Dim sMFG_YEAR As String: Dim sACCESSORY As String
Dim sSUP_DON_NAME As String: Dim sSUP_DON_ADDR As String: Dim sDEALER_NAME As String
Dim sDEALER_ADDR As String: Dim sDIM_WIDTH As String: Dim sDIM_LENGTH As String
Dim sDIM_HEIGHT As String: Dim sWEIGHT As String: Dim sPLAY_LOAD As String
Dim sGROSS_WT As String: Dim sIMAGE_ID As String: Dim sIMAGE_TYPE As String
Dim sEQ_CON_ID As String: Dim sPART_REQUEST_DATE As String
Dim sDOC_DATE As String
Dim sRECEIPT_ORDER
Dim sHORSE_POWER
Dim sLUB_WARRANTY_EFF_DATE
Dim sLUB_WARRANTY_EXP_DATE
Dim sLUB_WARRANTY_METER
Dim sAFTER_SERVICE_REMARK
Dim sWARRANTY_REMARK
Dim sCAPACITY As String
Dim sVerifyName As String: Dim sVerifyPos As String
Dim sCreateName As String: Dim sCreatePos As String
Dim sF1281_D_ID As String
Dim sEqGroupCode As String



   Input_UpdVarData = False

   
   sVerifyName = cboVerifyName.Text
   sVerifyPos = txtVeriFyPos.Text
   
   sCreateName = cboCreateName.Text
   sCreatePos = txtCreatePos.Text
   
   sEQ_CON_ID = mEQ_CON_ID
   sF1281_D_ID = mF1281_D_ID 'รหัสอ้างอิงรายละเอียดการตรวจรับ
   sEQ_CON_NO = Trim$(txtCon_no.Text)           'เลขที่สัญญา/หนังสืออนุมัติ
   sPART_REQUEST_NO = Trim$(txtReceipt.Text)     'เลขที่ใบเบิก
   If mskDate(mCONST_REQUEST_DATE).Text <> gConstMskDate Then
      sPART_REQUEST_DATE = DateDMY2YMD(mskDate(mCONST_REQUEST_DATE).Text)
   End If
   sRECEIPT_DATES = DateDMY2YMD(mskDate(mCONST_RECEIPT_DATE).Text) 'วันที่ตรวจรับ
   sDOC_DATE = DateDMY2YMD(mskDate(mCONST_DOC_DATE).Text) 'วันที่

   If cboType_Money.listindex = -1 Then  'รหัสอ้างอิงของประเภทเงิน
      sEQ_MONEY_TYPE_CODE = mEQ_MONEY_TYPE_CODE_OLD
   Else
      sEQ_MONEY_TYPE_CODE = CheckcboMoneyintoText(cboType_Money.listindex, False)
   End If
   If cboOk.listindex = -1 Then  'รหัสวิธีการได้มา
      sREF_TYPE_CODE = mREF_TYPE_CODE_OLD
   Else
      sREF_TYPE_CODE = CheckCboOkintoText(cboOk.listindex, False)
   End If

'   sEQ_MONEY_TYPE_CODE = CheckcboMoneyintoText(cboType_Money.ListIndex, False)   'รหัสอ้างอิงของประเภทเงิน
'   sREF_TYPE_CODE = CheckCboOkintoText(cboOk.ListIndex, False) 'รหัสวิธีการได้มา


   sECO_LIFE_MOF = Trim$(txtOld.Text)           'อายุการใช้งานกรมบัญชีกลาง
   sECO_LIFE_DOH = Trim$(txtOld_Doh.Text)      'อายุการใช้งานกรมทางหลวง
   sTAX_MONTH = CThaiLongToMonthNumber(cboTax_Date.Text) 'งวดภาษี
   If mskDate(mCONST_LICENSE_DATE).Text <> gConstMskDate Then sLICENSE_DATE = DateDMY2YMD(mskDate(mCONST_LICENSE_DATE).Text)           'วันที่จดทะเบียน

   sWARRANTY_EFF_DATE = DateDMY2YMD(mskDate(mCONST_WARRANTY_EFF_DATE).Text)     'วันที่เริ่มการรับประกัน
   sWARRANTY_EXP_DATE = DateDMY2YMD(mskDate(mCONST_WARRANTY_EXP_DATE).Text)     'วันที่สิ้นสุดการรับประกัน
   sWARRANTY_METER = Trim$(txtMeter.Text)                'มิเตอร์สิ้นสุดการรับประกัน
   sPC_COUNTRY = Trim$(txtcountry.Text)                  'ประเทศที่ผลิต
   sEQ_TYPE_CODE = Trim$(txtEng_id.Text)                 'รหัสเครื่องจักร

   sEQ_CAP_CODE = Trim$(txtCap_id.Text)                  'รหัสสมรรถนะ

   sEN_TYPE_CODE = Trim$(cboType_oil.Text) 'รหัสต้นกำลัง
   sEQ_MAKE_CODE = Trim$(txtMake_id.Text)       'รหัสยี่ห้อเครื่องจักร
   sEQ_MODEL_CODE = Trim$(txtModel_id.Text)     'รหัสรุ่นเครื่องจักร
   sEN_MAKE_CODE = Trim$(txtMakeMotor_id.Text)  'รหัสยี่ห้อเครื่องยนต์

   sEN_MODEL = Trim$(txtModel_Motor.Text)       'รุ่นเครื่องยนต์
   sCOLOR = Trim$(txtColor.Text)                'สีของเครื่องจักร
   sQUANTITY = Format_Number(Trim$(txtEng_Count.Text), 0, False)       'จำนวนเครื่องจักร
   sREC_QTY = mREC_QTY                          'จำนวนเครื่องจักรที่บันทึกไปแล้ว
   sCOST = Format_Number(Trim$(txtEng_Cost.Text), 2, False)          'ราคาเครื่องจักรต่อคัน
   sCON_COST = Format_Number(Trim$(txtContractCost.Text), 2, False)          'ราคารวม

   sMFG_YEAR = Trim$(txtYear_Product.Text)      'ปีค.ศ.ที่ผลิต
   sACCESSORY = Trim$(txtCar_Detail.Text)       'อุปกรณ์ประจำเครื่องจักร
   sSUP_DON_NAME = Trim$(txtVendor_name.Text)   'ชื่อผู้ขาย / บริจาค
   sSUP_DON_ADDR = Trim$(txtVendor_Add.Text)    'ที่อยู่ผู้ขาย / บริจาค
   sDEALER_NAME = Trim$(txtDealer_name.Text)     'ชื่อตัวแทนจำหน่าย

   sDEALER_ADDR = Trim$(txtDealer_Add.Text)     'ที่อยู่ตัวแทนจำหน่าย

   sDIM_WIDTH = Trim$(txtCar_Size(0).Text)    'ขนาดตัวเครื่องจักร กว้าง
   sDIM_LENGTH = Trim$(txtCar_Size(1).Text)  'ขนาดตัวเครื่องจักร ยาว
   sDIM_HEIGHT = Trim$(txtCar_Size(2).Text)    'ขนาดตัวเครื่องจักร สูง
   sWEIGHT = Format_Number(Trim$(txtCar_Weigth.Text), 2, False)        'น้ำหนักเครื่องจักร (กก.)

   sPLAY_LOAD = Format_Number(Trim$(txtCar_w1.Text), 2, False)          'น้ำหนักบรรทุก (กก.)
   sGROSS_WT = Format_Number(Trim$(txtCar_Weigth_Sum.Text), 2, False)   'น้ำหนักรวม (กก.)
   
   sEqGroupCode = Trim$(txtRent_id.Text)

   sIMAGE_ID = mIMAGE_ID
   sIMAGE_TYPE = mIMAGE_TYPE

   sRECEIPT_ORDER = Trim$(txtRecieptOrder.Text)
   sHORSE_POWER = Trim$(txtHorsePower.Text)
   sLUB_WARRANTY_METER = Trim$(txtWarrantyMeter.Text)
   sAFTER_SERVICE_REMARK = Trim$(txtAfterServiceRemark.Text)
   sWARRANTY_REMARK = Trim$(txtWarrentyRemark.Text)
   
   If mskDate(mCONST_LUB_WARRANTY_EFF_DATE).Text <> gConstMskDate Then
      sLUB_WARRANTY_EFF_DATE = DateDMY2YMD(mskDate(mCONST_LUB_WARRANTY_EFF_DATE).Text)
   Else
      sLUB_WARRANTY_EFF_DATE = ""
   End If
   
   If mskDate(mCONST_LUB_WARRANTY_EXP_DATE).Text <> gConstMskDate Then
      sLUB_WARRANTY_EXP_DATE = DateDMY2YMD(mskDate(mCONST_LUB_WARRANTY_EXP_DATE).Text)
   Else
      sLUB_WARRANTY_EXP_DATE = ""
   End If
   
   sCAPACITY = Trim$(txtCapacity.Text)

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_VERIFY_NAME", sVerifyName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_VERIFY_POS", sVerifyPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_CREATE_NAME", sCreateName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_CREATE_POS", sCreatePos) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_ORDER", sRECEIPT_ORDER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HORSE_POWER", sHORSE_POWER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LUB_WARRANTY_EFF_DATE", sLUB_WARRANTY_EFF_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LUB_WARRANTY_EXP_DATE", sLUB_WARRANTY_EXP_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LUB_WARRANTY_METER", sLUB_WARRANTY_METER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AFTER_SERVICE_REMARK", sAFTER_SERVICE_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WARRANTY_REMARK", sWARRANTY_REMARK) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_ID", sEQ_CON_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", sEQ_CON_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_REQUEST_NO", sPART_REQUEST_NO) Then GoTo BEFORE_EXIT
   If sPART_REQUEST_DATE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PART_REQUEST_DATE", sPART_REQUEST_DATE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE", sRECEIPT_DATES) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EQ_MONEY_TYPE_CODE", sEQ_MONEY_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_TYPE_CODE", sREF_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_MOF", sECO_LIFE_MOF) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_IN", sECO_LIFE_DOH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TAX_MONTH", sTAX_MONTH) Then GoTo BEFORE_EXIT

   If Trim$(sLICENSE_DATE) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "LICENSE_DATE", sLICENSE_DATE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "WARRANTY_EFF_DATE", sWARRANTY_EFF_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WARRANTY_EXP_DATE", sWARRANTY_EXP_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WARRANTY_METER", sWARRANTY_METER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PC_COUNTRY", sPC_COUNTRY) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sEQ_MAKE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_TYPE_CODE", sEN_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_CODE", sEQ_MODEL_CODE) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EN_MAKE_CODE", sEN_MAKE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MODEL", sEN_MODEL) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COLOR", sCOLOR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "QUANTITY", sQUANTITY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_QTY", sREC_QTY) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "COST", sCOST) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CON_COST", sCON_COST) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MFG_YEAR", sMFG_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACCESSORY", sACCESSORY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUP_DON_NAME", sSUP_DON_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUP_DON_ADDR", sSUP_DON_ADDR) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DEALER_NAME", sDEALER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEALER_ADDR", sDEALER_ADDR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIM_WIDTH", sDIM_WIDTH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIM_LENGTH", sDIM_LENGTH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIM_HEIGHT", sDIM_HEIGHT) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "WEIGHT", sWEIGHT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PLAY_LOAD", sPLAY_LOAD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GROSS_WT", sGROSS_WT) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "IMAGE_ID", sIMAGE_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "IMAGE_TYPE", sIMAGE_TYPE) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", org_center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CAPACITY", sCAPACITY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F1281_D_ID", sF1281_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_GROUP_CODE", sEqGroupCode) Then GoTo BEFORE_EXIT
   
   Input_UpdVarData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_UpdVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_UpdVarData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sEQ_CON_ID As String
Dim sREC_QTY As String

DeleteData = False

   sEQ_CON_ID = mEQ_CON_ID
   sREC_QTY = mREC_QTY

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_ID", sEQ_CON_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_QTY", sREC_QTY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.org_center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_DelEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function AddImage_ToSever(ByVal sFileName As String, ByVal FileID As Long) As Boolean
On Error GoTo ErrHandle
Dim mSmtis As clsSmtis
Set mSmtis = New clsSmtis

AddImage_ToSever = False

   If Not mSmtis.Connect(SmartTisC, gSmtisConnectType.EQUIP) Then GoTo BEFORE_EXIT
   If Not mSmtis.SendFile(SmartTisC, sFileName, FileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(SmartTisC)

AddImage_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "AddImage_ToSever")
   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
End Function

Private Function DeleteImage_FromSever(ByRef mFileID As Long) As Boolean
On Error GoTo ErrHandle
Dim mSmtis As clsSmtis
Set mSmtis = New clsSmtis

DeleteImage_FromSever = False

   If Trim$(mFileID) <> "" Then
      If Not mSmtis.Connect(SmartTisC, gSmtisConnectType.EQUIP) Then GoTo BEFORE_EXIT
      If Not mSmtis.RemoveFile(SmartTisC, mFileID) Then GoTo BEFORE_EXIT
      Call mSmtis.DisConnect(SmartTisC)
   End If
DeleteImage_FromSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "DeleteImage_FromSever")
   Err.Raise gErrhandler.LastErrNo, "DeleteImage_FromSever", gErrhandler.LastErrMsg
End Function

Private Sub loadGOfficer()
On Error GoTo ErrHandle
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT

   cboCreateName.Clone = gCboOfficer
   cboCreateName.LockLevel = cbsOffice

   cboVerifyName.Clone = gCboOfficer
   cboVerifyName.LockLevel = cbsOffice
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadGOfficer")
   Err.Raise gErrhandler.LastErrNo, "loadGOfficer", gErrhandler.LastErrMsg
End Sub

Private Function GetLastVerifyName() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
GetLastVerifyName = False

 pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetLastEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   cboCreateName.Text = SASDGetValue(gSaSc, rcode, "SIGN_CREATE_NAME")
   txtCreatePos.Text = SASDGetValue(gSaSc, rcode, "SIGN_CREATE_POS")
   cboVerifyName.Text = SASDGetValue(gSaSc, rcode, "SIGN_VERIFY_NAME")
   txtVeriFyPos.Text = SASDGetValue(gSaSc, rcode, "SIGN_VERIFY_POS")

GetLastVerifyName = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastVerifyName")
   Err.Raise gErrhandler.LastErrNo, "GetLastVerifyName", gErrhandler.LastErrMsg
End Function

Public Function LoadDataRent_id(ByRef ENG_ID As String, ByRef Rent_group As String, _
                                 ByRef sDatail As String, ByRef Rent_name As String, ByRef pDoh As String, ByRef pMOF As String, _
                                 Optional isIncludeStatus_Yes As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sEng_id As String
Dim sRent_group As String
Dim sStatus As String
Dim sOk As String

   LoadDataRent_id = False
   Rent_name = ""
   sEng_id = Trim$(ENG_ID)
   sRent_group = Trim$(Rent_group)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , sDatail) Then GoTo BEFORE_EXIT

   'Output Data
   If isIncludeStatus_Yes Then
      If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลกลุ่มค่าเช่าไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลกลุ่มค่าเช่าเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   Rent_name = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME") 'รายละเอียด
   pDoh = gSaSc.SASDGetValue(rcode, "ECO_LIFE_DOH")
   pMOF = gSaSc.SASDGetValue(rcode, "ECO_LIFE_MOF")

   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function

