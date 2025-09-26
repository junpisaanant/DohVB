VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS503 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7935
   ClientLeft      =   -570
   ClientTop       =   1725
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   7935
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   9
      Top             =   6660
      Width           =   11655
      Begin VB.CommandButton cmdPrintDetail 
         Caption         =   "พิมพ์รายละเอียด"
         Height          =   375
         Left            =   5490
         TabIndex        =   93
         Top             =   60
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   1410
         TabIndex        =   19
         Top             =   60
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   30
         TabIndex        =   3
         Top             =   60
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10290
         TabIndex        =   6
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   2775
         TabIndex        =   4
         Top             =   60
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   4125
         TabIndex        =   5
         Top             =   60
         Width           =   1335
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   45
      TabIndex        =   7
      Top             =   30
      Width           =   11670
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   350
         Left            =   90
         TabIndex        =   10
         Top             =   6220
         Width           =   11310
         Begin EMS.SmartTextBox txtUsrCreateDate 
            Height          =   315
            Left            =   4335
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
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
         Begin EMS.SmartTextBox txtUsrCreate 
            Height          =   315
            Left            =   1500
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   330
            Left            =   90
            TabIndex        =   13
            Top             =   90
            Width           =   11430
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สร้าง  "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   3120
               TabIndex        =   15
               Top             =   -15
               Width           =   1140
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้สร้าง  "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   360
               TabIndex        =   14
               Top             =   -15
               Width           =   1050
            End
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame5"
         Height          =   870
         Left            =   30
         TabIndex        =   8
         Top             =   120
         Width           =   11535
         Begin EMS_Control.SmartTab SmartTab 
            Height          =   375
            Left            =   60
            TabIndex        =   25
            Top             =   510
            Width           =   2865
            _ExtentX        =   5054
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
         Begin VB.Frame fraUIT1 
            BackColor       =   &H00FFFFFF&
            Height          =   480
            Left            =   3060
            TabIndex        =   20
            Top             =   390
            Width           =   5475
            Begin VB.OptionButton optD 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ไม่อนุมัติ"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   270
               Left            =   2610
               TabIndex        =   24
               Top             =   135
               Width           =   1050
            End
            Begin VB.OptionButton optA 
               BackColor       =   &H00FFFFFF&
               Caption         =   "อนุมัติ"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   255
               Left            =   1410
               TabIndex        =   23
               Top             =   135
               Width           =   1005
            End
            Begin VB.OptionButton optW 
               BackColor       =   &H00FFFFFF&
               Caption         =   "รออนุมัติ"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   255
               Left            =   45
               TabIndex        =   22
               Top             =   135
               Width           =   1005
            End
            Begin VB.OptionButton optX 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ยกเลิกอนุมัติ"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   255
               Left            =   4050
               TabIndex        =   21
               Top             =   135
               Value           =   -1  'True
               Width           =   1275
            End
         End
         Begin VB.OptionButton optY 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประจำปี"
            Height          =   255
            Left            =   3090
            TabIndex        =   0
            Top             =   90
            Width           =   1035
         End
         Begin VB.OptionButton optN 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ระหว่างปี"
            Height          =   255
            Left            =   4470
            TabIndex        =   1
            Top             =   90
            Width           =   1005
         End
         Begin EMS.SmartTextBox txtNum 
            Height          =   315
            Left            =   7860
            TabIndex        =   16
            Top             =   60
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   22
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   6630
            TabIndex        =   2
            Top             =   60
            Width           =   660
            _ExtentX        =   1164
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
         Begin VB.Label lblTotal 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00D1F1F0&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   10155
            TabIndex        =   89
            Top             =   480
            Width           =   1350
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รวมวงเงินงบประมาณ ที่อนุมัติทั้งสิ้น"
            ForeColor       =   &H00000000&
            Height          =   375
            Left            =   8505
            TabIndex        =   88
            Top             =   435
            Width           =   1605
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5700
            TabIndex        =   18
            Top             =   90
            Width           =   870
         End
         Begin VB.Label lblNum 
            BackStyle       =   0  'Transparent
            Caption         =   "ครั้งที่"
            ForeColor       =   &H00000000&
            Height          =   165
            Left            =   7410
            TabIndex        =   17
            Top             =   90
            Width           =   375
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   5205
         Index           =   1
         Left            =   90
         TabIndex        =   62
         Top             =   1020
         Width           =   11475
         Begin VB.Frame Frame9 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้อนุมัติแผน"
            Height          =   2055
            Left            =   7680
            TabIndex        =   78
            Top             =   1170
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   2250
               Style           =   1  'Graphical
               TabIndex        =   79
               TabStop         =   0   'False
               Top             =   1200
               Width           =   315
            End
            Begin EMS.SmartTextBox txtApprPos 
               Height          =   315
               Left            =   960
               TabIndex        =   80
               Top             =   840
               Width           =   2385
               _ExtentX        =   4207
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   100
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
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
               Index           =   4
               Left            =   960
               TabIndex        =   81
               Top             =   1200
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboApprName 
               Height          =   315
               Left            =   270
               TabIndex        =   82
               Top             =   420
               Width           =   3105
               _ExtentX        =   5477
               _ExtentY        =   556
               LockLevel       =   1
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
            Begin VB.Label lblAppr 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   240
               TabIndex        =   84
               Top             =   840
               Width           =   600
            End
            Begin VB.Label lblApprDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Left            =   375
               TabIndex        =   83
               Top             =   1230
               Width           =   480
            End
         End
         Begin VB.Frame Frame8 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้ตรวจสอบ"
            Height          =   2055
            Left            =   3990
            TabIndex        =   71
            Top             =   1170
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   2250
               Style           =   1  'Graphical
               TabIndex        =   72
               TabStop         =   0   'False
               Top             =   1200
               Width           =   315
            End
            Begin EMS.SmartTextBox txtApprAuditPos 
               Height          =   315
               Left            =   960
               TabIndex        =   73
               Top             =   840
               Width           =   2385
               _ExtentX        =   4207
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   100
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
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
               Index           =   3
               Left            =   960
               TabIndex        =   74
               Top             =   1200
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboApprAuditName 
               Height          =   315
               Left            =   270
               TabIndex        =   75
               Top             =   390
               Width           =   3105
               _ExtentX        =   5477
               _ExtentY        =   556
               LockLevel       =   1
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
            Begin VB.Label lblApprAuditPos 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   240
               TabIndex        =   77
               Top             =   840
               Width           =   600
            End
            Begin VB.Label lblApprAuditDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Left            =   375
               TabIndex        =   76
               Top             =   1200
               Width           =   480
            End
         End
         Begin VB.Frame Frame7 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้ทำรายงาน"
            Height          =   2055
            Left            =   270
            TabIndex        =   64
            Top             =   1140
            Width           =   3500
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   2
               Left            =   2220
               Style           =   1  'Graphical
               TabIndex        =   65
               TabStop         =   0   'False
               Top             =   1200
               Width           =   315
            End
            Begin EMS.SmartTextBox txtApprReportPos 
               Height          =   315
               Left            =   930
               TabIndex        =   66
               Top             =   840
               Width           =   2385
               _ExtentX        =   4207
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   100
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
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
               Index           =   2
               Left            =   930
               TabIndex        =   67
               Top             =   1200
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboApprReportName 
               Height          =   315
               Left            =   210
               TabIndex        =   68
               Top             =   390
               Width           =   3105
               _ExtentX        =   5477
               _ExtentY        =   556
               LockLevel       =   1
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
            Begin VB.Label lblApprReportDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Left            =   345
               TabIndex        =   70
               Top             =   1200
               Width           =   480
            End
            Begin VB.Label lblApprReportPos 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   210
               TabIndex        =   69
               Top             =   840
               Width           =   600
            End
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไขข้อมูลการลงนาม"
            Height          =   375
            Left            =   9510
            TabIndex        =   63
            Top             =   4680
            Width           =   1815
         End
         Begin VB.CommandButton cmdSave 
            Caption         =   "บันทึก"
            Height          =   375
            Left            =   8640
            TabIndex        =   85
            Top             =   4680
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ยกเลิก"
            Height          =   375
            Left            =   9990
            TabIndex        =   86
            Top             =   4680
            Width           =   1335
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   5205
         Index           =   0
         Left            =   90
         TabIndex        =   26
         Top             =   1020
         Width           =   11475
         Begin VB.Frame Frame1 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Height          =   4980
            Left            =   60
            TabIndex        =   27
            Top             =   180
            Width           =   11370
            Begin VB.CommandButton cmdEquip 
               Caption         =   "เลือกเครื่องจักรกล"
               Height          =   375
               Left            =   30
               TabIndex        =   87
               Top             =   2010
               Width           =   1665
            End
            Begin VB.Frame Frame4 
               BackColor       =   &H00E8EFE0&
               Height          =   585
               Left            =   90
               TabIndex        =   52
               Top             =   2370
               Width           =   11250
               Begin EMS.SmartTextBox txtEst_Repair 
                  Height          =   315
                  Left            =   6690
                  TabIndex        =   53
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1410
                  _ExtentX        =   2487
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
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
               Begin EMS.SmartTextBox txtEst_Part 
                  Height          =   315
                  Left            =   9225
                  TabIndex        =   54
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1590
                  _ExtentX        =   2805
                  _ExtentY        =   556
                  Alignment       =   1
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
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
               Begin EMS.SmartTextBox txtMachineName 
                  Height          =   315
                  Left            =   2190
                  TabIndex        =   55
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   3015
                  _ExtentX        =   5318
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
               Begin EMS.SmartTextBox txtMachine 
                  Height          =   315
                  Left            =   1050
                  TabIndex        =   56
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1125
                  _ExtentX        =   1984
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
               Begin VB.Label lblPersonalName 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เครื่องจักรกล"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   -1455
                  TabIndex        =   61
                  Top             =   225
                  Width           =   2460
               End
               Begin VB.Label Label6 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประมาณค่าจ้างซ่อม"
                  ForeColor       =   &H00000000&
                  Height          =   225
                  Left            =   5220
                  TabIndex        =   60
                  Top             =   240
                  Width           =   1410
               End
               Begin VB.Label Label7 
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  ForeColor       =   &H00000000&
                  Height          =   225
                  Left            =   8145
                  TabIndex        =   59
                  Top             =   240
                  Width           =   375
               End
               Begin VB.Label Label12 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าอะไหล่"
                  ForeColor       =   &H00000000&
                  Height          =   225
                  Left            =   8460
                  TabIndex        =   58
                  Top             =   240
                  Width           =   735
               End
               Begin VB.Label Label13 
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  ForeColor       =   &H00000000&
                  Height          =   225
                  Left            =   10845
                  TabIndex        =   57
                  Top             =   240
                  Width           =   375
               End
            End
            Begin VB.Frame Frame3 
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   0  'None
               Caption         =   "ข้อมูลเงินเดือน"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   2205
               Left            =   9900
               TabIndex        =   49
               Top             =   -45
               Width           =   1410
               Begin GridEX20.GridEX grdEX_Plan_D 
                  Height          =   1950
                  Left            =   30
                  TabIndex        =   50
                  TabStop         =   0   'False
                  Top             =   75
                  Width           =   1380
                  _ExtentX        =   2434
                  _ExtentY        =   3440
                  Version         =   "2.0"
                  BoundColumnIndex=   ""
                  ReplaceColumnIndex=   ""
                  EmptyRows       =   -1  'True
                  HeaderStyle     =   3
                  MethodHoldFields=   -1  'True
                  AllowColumnDrag =   0   'False
                  AllowEdit       =   0   'False
                  BorderStyle     =   3
                  GroupByBoxVisible=   0   'False
                  DataMode        =   99
                  ColumnHeaderHeight=   285
                  IntProp1        =   0
                  IntProp2        =   0
                  IntProp7        =   0
                  FormatStylesCount=   6
                  FormatStyle(1)  =   "frmEMSS503.frx":0000
                  FormatStyle(2)  =   "frmEMSS503.frx":015C
                  FormatStyle(3)  =   "frmEMSS503.frx":020C
                  FormatStyle(4)  =   "frmEMSS503.frx":02C0
                  FormatStyle(5)  =   "frmEMSS503.frx":0398
                  FormatStyle(6)  =   "frmEMSS503.frx":0450
                  ImageCount      =   0
                  PrinterProperties=   "frmEMSS503.frx":0530
               End
            End
            Begin VB.Frame Frame10 
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   0  'None
               Caption         =   "Frame5"
               Height          =   2100
               Left            =   30
               TabIndex        =   28
               Top             =   2820
               Width           =   11430
               Begin VB.CommandButton cmdApprove 
                  Caption         =   "แก้ไขรายการ"
                  Height          =   420
                  Left            =   9975
                  TabIndex        =   48
                  Top             =   1560
                  Width           =   1215
               End
               Begin VB.Frame fraX 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "เหตุผลการยกเลิก"
                  Height          =   615
                  Left            =   60
                  TabIndex        =   42
                  Top             =   1485
                  Width           =   9735
                  Begin VB.CommandButton cmdCalen 
                     Height          =   315
                     Index           =   1
                     Left            =   2640
                     Picture         =   "frmEMSS503.frx":0708
                     Style           =   1  'Graphical
                     TabIndex        =   43
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   375
                  End
                  Begin MSMask.MaskEdBox mskDate 
                     Height          =   285
                     Index           =   1
                     Left            =   1560
                     TabIndex        =   44
                     Top             =   210
                     Width           =   1050
                     _ExtentX        =   1852
                     _ExtentY        =   503
                     _Version        =   393216
                     Appearance      =   0
                     MaxLength       =   10
                     Mask            =   "##/##/####"
                     PromptChar      =   "_"
                  End
                  Begin EMS.SmartTextBox txtRemark_Cancel 
                     Height          =   315
                     Left            =   4200
                     TabIndex        =   45
                     Top             =   180
                     Width           =   5430
                     _ExtentX        =   9578
                     _ExtentY        =   556
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   16777215
                     MaxValue        =   250
                     ScrollBars      =   0
                     TabOnEnter      =   0   'False
                     Text            =   ""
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
                     Alignment       =   1  'Right Justify
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     Caption         =   "เหตุผลยกเลิก"
                     ForeColor       =   &H00000000&
                     Height          =   210
                     Left            =   3180
                     TabIndex        =   47
                     Top             =   225
                     Width           =   960
                  End
                  Begin VB.Label Label1 
                     Alignment       =   2  'Center
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     Caption         =   "วันที่ยกเลิกอนุมัติ"
                     ForeColor       =   &H00000000&
                     Height          =   210
                     Left            =   150
                     TabIndex        =   46
                     Top             =   240
                     Width           =   1455
                  End
               End
               Begin VB.Frame fraA 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "รายละเอียดการอนุมัติ"
                  Height          =   1305
                  Left            =   60
                  TabIndex        =   29
                  Top             =   150
                  Width           =   11250
                  Begin VB.CommandButton cmdFind 
                     Caption         =   "..."
                     Height          =   330
                     Left            =   2475
                     TabIndex        =   35
                     TabStop         =   0   'False
                     Top             =   510
                     Width           =   375
                  End
                  Begin VB.OptionButton optOwnerOrg 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "ต้นสังกัด"
                     Height          =   255
                     Left            =   45
                     TabIndex        =   34
                     Top             =   255
                     Value           =   -1  'True
                     Width           =   1095
                  End
                  Begin VB.OptionButton optOtherOrg 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "ให้หน่วยงานอื่นซ่อม"
                     Height          =   285
                     Left            =   45
                     TabIndex        =   33
                     Top             =   555
                     Width           =   1710
                  End
                  Begin EMS.SmartTextBox txtBudget_Repair 
                     Height          =   315
                     Left            =   8940
                     TabIndex        =   30
                     Top             =   525
                     Width           =   1770
                     _ExtentX        =   3122
                     _ExtentY        =   556
                     Alignment       =   1
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
                     MaxValue        =   0
                     MaxLength       =   22
                     ScrollBars      =   0
                     TabOnEnter      =   0   'False
                     Text            =   ""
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
                  Begin EMS.SmartTextBox txtBudget_Part 
                     Height          =   315
                     Left            =   8940
                     TabIndex        =   31
                     Top             =   885
                     Width           =   1770
                     _ExtentX        =   3122
                     _ExtentY        =   556
                     Alignment       =   1
                     BorderStyle     =   0
                     BorderColor     =   0
                     DisableForeColor=   0
                     InputStyle      =   3
                     MaxValue        =   0
                     MaxLength       =   22
                     ScrollBars      =   0
                     TabOnEnter      =   0   'False
                     Text            =   ""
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
                  Begin EMS.SmartTextBox txtOtherName 
                     Height          =   315
                     Left            =   2880
                     TabIndex        =   32
                     TabStop         =   0   'False
                     Top             =   525
                     Width           =   4245
                     _ExtentX        =   7488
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
                     Height          =   285
                     Left            =   1755
                     TabIndex        =   36
                     Top             =   540
                     Width           =   720
                     _ExtentX        =   1270
                     _ExtentY        =   503
                     _Version        =   393216
                     Appearance      =   0
                     MaxLength       =   6
                     Mask            =   "###-##"
                     PromptChar      =   "_"
                  End
                  Begin EMS.SmartTextBox txtEcoLife 
                     Height          =   315
                     Left            =   9975
                     TabIndex        =   90
                     Top             =   180
                     Width           =   735
                     _ExtentX        =   1296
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
                  Begin VB.Label lblEcoLife 
                     Alignment       =   1  'Right Justify
                     AutoSize        =   -1  'True
                     BackColor       =   &H80000009&
                     BackStyle       =   0  'Transparent
                     Caption         =   "กำหนดอายุการใช้งานมาตรฐานใหม่"
                     ForeColor       =   &H00FF0000&
                     Height          =   195
                     Left            =   7440
                     TabIndex        =   92
                     Top             =   240
                     Width           =   2475
                  End
                  Begin VB.Label lblData 
                     Alignment       =   1  'Right Justify
                     AutoSize        =   -1  'True
                     BackColor       =   &H80000009&
                     BackStyle       =   0  'Transparent
                     Caption         =   "ปี"
                     ForeColor       =   &H00000000&
                     Height          =   195
                     Index           =   3
                     Left            =   10785
                     TabIndex        =   91
                     Top             =   210
                     Width           =   105
                  End
                  Begin VB.Label Label17 
                     Alignment       =   1  'Right Justify
                     AutoSize        =   -1  'True
                     BackStyle       =   0  'Transparent
                     Caption         =   "งบประมาณค่าจ้างซ่อม"
                     ForeColor       =   &H00FF0000&
                     Height          =   195
                     Left            =   7380
                     TabIndex        =   41
                     Top             =   585
                     Width           =   1485
                  End
                  Begin VB.Label Label18 
                     BackStyle       =   0  'Transparent
                     Caption         =   "บาท"
                     ForeColor       =   &H00000000&
                     Height          =   285
                     Left            =   10770
                     TabIndex        =   40
                     Top             =   585
                     Width           =   375
                  End
                  Begin VB.Label Label19 
                     Alignment       =   1  'Right Justify
                     AutoSize        =   -1  'True
                     BackStyle       =   0  'Transparent
                     Caption         =   "งบประมาณค่าอะไหล่"
                     ForeColor       =   &H00FF0000&
                     Height          =   195
                     Left            =   7455
                     TabIndex        =   39
                     Top             =   945
                     Width           =   1395
                  End
                  Begin VB.Label Label20 
                     BackStyle       =   0  'Transparent
                     Caption         =   "บาท"
                     ForeColor       =   &H00000000&
                     Height          =   330
                     Left            =   10785
                     TabIndex        =   38
                     Top             =   945
                     Width           =   315
                  End
                  Begin VB.Label lblOwnerOrg 
                     Appearance      =   0  'Flat
                     BackColor       =   &H00FFFFFF&
                     BackStyle       =   0  'Transparent
                     Caption         =   "330 : สำนักทางหลวงที่13 (ประจวบคีรีขันธ์)"
                     ForeColor       =   &H00000000&
                     Height          =   210
                     Left            =   1755
                     TabIndex        =   37
                     Top             =   255
                     Width           =   3825
                  End
               End
            End
            Begin GridEX20.GridEX grdEX_Plan 
               Height          =   1950
               Left            =   45
               TabIndex        =   51
               Top             =   30
               Width           =   9825
               _ExtentX        =   17330
               _ExtentY        =   3440
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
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
               FormatStyle(1)  =   "frmEMSS503.frx":0E08
               FormatStyle(2)  =   "frmEMSS503.frx":0F64
               FormatStyle(3)  =   "frmEMSS503.frx":1014
               FormatStyle(4)  =   "frmEMSS503.frx":10C8
               FormatStyle(5)  =   "frmEMSS503.frx":11A0
               FormatStyle(6)  =   "frmEMSS503.frx":1258
               ImageCount      =   0
               PrinterProperties=   "frmEMSS503.frx":1338
            End
         End
      End
   End
End
Attribute VB_Name = "frmEMSS503"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private mMode As Enum_ScrMode

Private Const MODULE_NAME = "frmEMSS503"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "อนุมัติเครื่องจักรกลซ่อมปรับปรุงสภาพ"

'######################## grid  แผนการซ่อม #################################

Private Const CONST_COL_COUNT = 62
Private Const CONST_FLAG_YEARLY_NAME = 0             '[n] Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_STATUS_NAME = 1                  '[n]   สถานะการอนุมัติW: รออนุมัติA: อนุมัติD: ไม่อนุมัติX: ยกเลิกอนุมัติ
Private Const CONST_EQ_ORDER = 2                     '[n] ความสำคัญในการซ่อมปรับปรุงสภาพ
Private Const CONST_DOH_NO = 3                       '[n]   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 4                     '[n] ชื่อเครื่องจักรกล
Private Const CONST_EQ_MAKE_NAME_MODEL_NAME = 5       '[n]   ยี่ห้อ / '[n]  รุ่น
Private Const CONST_OWNER_ORG_CODE_SCODE = 6         '[n] สังกัดหน่วยงาน
Private Const CONST_ORG_CODE_SCODE_PLAN = 7
Private Const CONST_METER = 8                        '[n] มิเตอร์
Private Const CONST_EXCEED_NAME = 9                  '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_MONTH10 = 10                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 10Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH11 = 11                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 11Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH12 = 12                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 12Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH1 = 13                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 1Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH2 = 14                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 2Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH3 = 15                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 3Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH4 = 16                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 4Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH5 = 17                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 5Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH6 = 18                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 6Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH7 = 19                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 7Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH8 = 20                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 8Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH9 = 21                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 9Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_TOTAL = 22                        'ประมาณค่าจ่างซ่อม + ประมาณค่าอะไหล่
Private Const CONST_EFFORT = 23                       '[n]   เวลาทำการ (คน / วัน)
Private Const CONST_BUDGET_REPAIR = 24                '[n]  งบประมาณค่าจ้างซ่อม
Private Const CONST_BUDGET_PART = 25                  '[n] งบประมาณค่าอะไหล่
Private Const CONST_APPROVE_DATE = 26                 '[n]   วันที่อนุมัติ/ไม่อนุมัติ
Private Const CONST_ORG_CODE_SCODE_REPAIR = 27        '[n]   รหัส ของหน่วยงานที่ให้ซ่อม
Private Const CONST_REMARK_REQ = 28                   '[n]  เหตุผลเพิ่มเติม
Private Const CONST_DOH_ID = 29                       '[n]   ID ของ เครื่องจักรกล
Private Const CONST_MAJOR_ID = 30                     '[n]   ID ของ MAJOR_ID
Private Const CONST_FLAG_YEARLY = 31                  '[n] Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_OWNER_ORG_ID = 32                 '[n] ID ของ หน่วยงานที่เครื่องจักรกลสังกัด
Private Const CONST_EXCEED = 33                       '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_STATUS = 34                       '[n]   สถานะการอนุมัติW: รออนุมัติA: อนุมัติD: ไม่อนุมัติX: ยกเลิกอนุมัติ
Private Const CONST_REQ_CREATE_USER = 35              '[n]   รหัสผู้ใช้ ที่ทำแผนซ่อมปรับปรุงสภาพ
Private Const CONST_REQ_CREATE_DATETIME = 36          '[n]  วันเวลา ที่ทำแผนซ่อมปรับปรุงสภาพ
Private Const CONST_REQ_UPDATE_USER = 37              '[n]   รหัสผู้ใช้ ที่เปลี่ยนแผนซ่อมฯ
Private Const CONST_REQ_UPDATE_DATETIME = 38          '[n]  วันเวลา ที่เปลี่ยนแผนซ่อมปรับปรุงสภาพ
Private Const CONST_FLAG_OWNER_REPAIR = 39            '[n] Flag ให้หน่วยงานซ่อมY = ซ่อมเองN = หน่วยงานอื่นซ่อม
Private Const CONST_ORG_ID_REPAIR = 40                '[n]  Id ของหน่วยงานที่ให้ซ่อม
Private Const CONST_EST_REPAIR_EXPENSE = 41           '[n]   ประมาณค่าจ่างซ่อม
Private Const CONST_EST_PART_EXPENSE = 42             '[n]  ประมาณค่าอะไหล่
Private Const CONST_APP_CREATE_USER = 43              '[n]   รหัสผู้ใช้ ที่อนุมัติเครื่องจักรกลให้ซ่อมปรับปรุงสภาพ
Private Const CONST_APP_CREATE_DATETIME = 44          '[n]  วันเวลา ที่อนุมัติเครื่องจักรกลให้ซ่อมปรับปรุงสภาพ
Private Const CONST_AMOUNT = 45  'วงเงินการซ่อมปรับปรุงสภาพ
Private Const CONST_CANCEL_DATE = 46  'วันที่ยกเลิกอนุมัติ
Private Const CONST_CANCEL_REMARK = 47  'หมายเหตุยกเลิกอนุมัติ
Private Const CONST_ORG_NAME_REPAIR = 48 'ชื่อหน่วยงานที่ให้ซ่อม
Private Const CONST_ECO_LIFE_DOH = 49 'อายุการใช้งาน
Private Const CONST_INCREASE_AGE = 50 'INCREASE_AGE
Private Const CONST_OWNER_ORG_NAME = 51 'OWNER_ORG_NAME
Private Const CONST_ORG_ID_PLAN = 52
Private Const CONST_ReportName = 53
Private Const CONST_ReportPos = 54
Private Const CONST_ReportDate = 55
Private Const CONST_AuditName = 56
Private Const CONST_AuditPos = 57
Private Const CONST_AuditDate = 58
Private Const CONST_ApprName = 59
Private Const CONST_ApprPos = 60
Private Const CONST_ApprDate = 61

Private Const CONST_SERVICE_OPTION_PRINT = "1"

Private ReportName As String
Private ReportPos As String
Private ReportDate As String
Private AuditName As String
Private AuditPos As String
Private AuditDate As String
Private ApprName As String
Private ApprPos As String
Private ApprDate As String

Private mCArray_Plan As CGrdArray
Private mCGridEx_Plan As CGridEX
Private ApprFlagAdd As Boolean

Private mCArray_PlanPrint As CGrdArray

'######################## grid  ซ่อม #################################
Private Const CONST_COL_COUNT_D = 4
Private Const CONST_EQ_SYSTEM_CODE_D = 0 '[n] รหัสระบบ
Private Const CONST_REPAIR_D = 1 ' ซ่อม
Private Const CONST_EQ_SYSTEM_ID_D = 2 '[n]   ID ของ ระบบที่ซ่อม
Private Const CONST_MAJOR_ID_D = 3 '[n] ID ของ MAJOR_ID

Private mCArray_Plan_D As CGrdArray
Private mCGridEx_Plan_D As CGridEX
Private mClsPlan_D As clsPlan

Private iMode As Enum_ScrMode

Private PlanApprID As String
Private BudgetYear As String
Private Period As String
Private TypeYear As String
Private FlagStatus As String

Private Sub SplitOrg_Tag(ByRef sOrg_ID As String, ByRef sOrg_Center As String)
On Error GoTo ErrHandle
Dim sData As String
Dim ASplit As Variant
'sData = Trim$(lblOrg_Code.tag)
ASplit = Split(sData, "|")
sOrg_ID = ASplit(0)
sOrg_Center = ASplit(1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOrg_Tag")
   err.Raise gErrhandler.LastErrNo, "SetOrg_Tag", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   optY.value = False
   optN.value = False
   txtYear.Text = ""
   txtNum.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   optY.Enabled = pFlag
   optN.Enabled = pFlag
   txtYear.Locked = Not pFlag

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If optY.value = False And optN.value = False Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประจำปีหรือระหว่างปี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
  If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
  End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   DeleteData = False
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "PLAN_APPR_ID", PlanApprID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E5_DelPlanRepairAppr", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   DeleteData = True
      
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
'   Dim BudgetYear As String
   Dim FlagYear As String

   SaveData = False

   BudgetYear = Trim$(txtYear.Text)

   If optY.value = True Then
      FlagYear = FLAG_Y
   Else
      FlagYear = FLAG_N
   End If
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "APPR_REPORT_NAME", Trim$(cboApprReportName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_REPORT_POS", Trim$(txtApprReportPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_REPORT_DATE", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_AUDIT_NAME", Trim$(cboApprAuditName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_AUDIT_POS", Trim$(txtApprAuditPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_AUDIT_DATE", DateDMY2YMD(mskDate(3).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_NAME", Trim$(cboApprName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_POS", Trim$(txtApprPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_DATE", DateDMY2YMD(mskDate(4).Text)) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", BudgetYear) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR_YEARLY", FlagYear) Then GoTo BEFORE_EXIT
   
      If Not modUtil.CallService(gSASc, "E5_InsPlanRepairAppr", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
      
      PlanApprID = gSASc.SASDGetValue(rcode, "PLAN_APPR_ID")
      BudgetYear = txtYear.Text
   Else: iMode = edit
      If Not SASDAddVar(gSASc, pSASD, "PLAN_APPR_ID", PlanApprID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSASc, "E5_UpdPlanRepairAppr", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
'  If iMode = Add Then
'      mCArray_Plan.Clear
'      mCGridEx_Plan.Rebind
'
'      iMode = Initial
'      Call ClearField
'      Call SetControl(False)
'      Call SetMode(Me, iMode)
'   Else: iMode = Edit
'      iMode = Ready
'      Call SetControl(False)
'      Call SetMode(Me, iMode)
'   End If
'
'   mLock.UnlockUI
'   cmdAdd.SetFocus
'   txtYear.enabled = True
'   fraUIT1.enabled = True

   If Not GetPlanRepairAppr Then
      GoTo BEFORE_EXIT
   End If
      
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetControl(False)
   Call SetNameMode(False)
   
   
   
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS503_1
   
   Call ClearDetail
   Call ClearField
   
   mCArray_Plan.Clear
   mCGridEx_Plan.Rebind
   mCArray_Plan_D.Clear
   mCGridEx_Plan_D.Rebind
   
'   iMode = Add
'   Call SetControl(True)
'   Call SetMode(Me, iMode)
'   ApprFlagAdd = True
'   mLock.UnlockUI
'   txtYear.SetFocus

   Set frm = New frmEMSS503_1
   frm.show vbModal
   
   If Not frm.SelectOK Then
      GoTo BEFORE_EXIT
   End If
   
   PlanApprID = frm.PlanApprID
   BudgetYear = frm.BudgetYear
   
   If Not GetPlanRepairAppr Then
      GoTo BEFORE_EXIT
   End If

   iMode = Ready
   Call SetControl(False)
   Call SetMode(Me, iMode)

   txtYear.Enabled = True
   Screen.MousePointer = vbDefault
   
   If optA.value = True Then
      cmdPrint.Visible = True
      cmdPrintDetail.Visible = True
   Else
      cmdPrint.Visible = False
      cmdPrintDetail.Visible = False
   End If

   fraUIT1.Enabled = True

BEFORE_EXIT:
   Set frm = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim strMsg As String
   
   If optY.value = True Then
      strMsg = " อนุมัติเครื่องจักรกลซ่อมปรับปรุงสภาพ ประจำปีงบประมาณ " & txtYear.Text & " "
   ElseIf optN.value = True Then
      strMsg = " อนุมัติเครื่องจักรกลซ่อมปรับปรุงสภาพ ระหว่างปีงบประมาณ " & txtYear.Text & " ครั้งที่ " & txtNum.Text & " "
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, strMsg), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearDetail
   Call ClearField
   
   mCArray_Plan.Clear
   mCGridEx_Plan.Rebind
   mCArray_Plan_D.Clear
   mCGridEx_Plan_D.Rebind
   
   iMode = initial
   Call SetControl(False)
   Call SetMode(Me, iMode)
   Call Chk_Enable_Master(ERR_CODE_NO_DATA)
   txtYear.Text = ""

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetControl(False)
   Call SetNameMode(True)
   ApprFlagAdd = False
   mLock.UnlockUI
   txtYear.Enabled = False

BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdPrintDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mClsReport As clsReport
   Dim mFlagAll As String
   Dim sOrg_ID As String, sOrg_Center As String
   Dim errCode As Long

   If optY.value = True Then ' ประจำปี
      mFlagAll = FLAG_Y
   ElseIf optN.value = True Then  ' ระหว่างปี
      mFlagAll = FLAG_N
   End If

    Set mClsReport = New clsRptEMSF501d
'**************  Load Form Preview **************
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Call mClsReport.AddParam("EMSS503", "FORM")
   Call mClsReport.AddParam(PlanApprID, "PLAN_APPR_ID")
   Call mClsReport.AddParam(val(txtNum.Text), "PERIOD")
   Call mClsReport.AddParam(mFlagAll, "FLAG_ALL")
   Call mClsReport.AddParam(gUser.ORG_ID, "ORG_ID")
   Call mClsReport.AddParam(txtYear.Text, "YEAR_REPORT")
   Call mClsReport.AddParam(GetServerUserDate, "DATE_TIME")

'***************** Preview Report *****************
   If Not mClsReport.Previews(errCode) Then GoTo BEFORE_EXIT
'**************** Show Report **********************
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintDetail_Click")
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
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   If Not GetPlanRepairAppr Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetControl(False)
   Call SetMode(Me, iMode)

   txtYear.Enabled = True
   Screen.MousePointer = vbDefault

   fraUIT1.Enabled = True

   Call SetNameMode(False)
   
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

Private Function getTitle() As String
   getTitle = ""
   If optW.value = True Then
      getTitle = "รออนุมัติเครื่องจักรกล"
   ElseIf optA.value = True Then
      getTitle = "อนุมัติเครื่องจักรกล"
   ElseIf optD.value = True Then
      getTitle = "ไม่อนุมัติเครื่องจักรกล"
   ElseIf optX.value = True Then
      getTitle = "ยกเลิกอนุมัติเครื่องจักรกล"
   End If
End Function

Private Function getCase() As Integer
   getCase = 0
   If optW.value = True Then
      getCase = 1
   ElseIf optA.value = True Then
      getCase = 2
   ElseIf optD.value = True Then
      getCase = 3
   ElseIf optX.value = True Then
      getCase = 4
   End If
End Function

Private Sub cmdEquip_Click()
On Error GoTo ErrHandle

   Dim frm As frmEMSS521
   Set frm = New frmEMSS521
   
   frm.setTitle = getTitle
   frm.setCase = getCase
   frm.setBudgetYear = txtYear.Text
   frm.setPeriod = txtNum.Text
   frm.setPlanApprID = PlanApprID
   
   Load frm
   frm.show vbModal
   Unload frm

   If Not GetPlanRepairAppr Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquip_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMachine As String
Dim mFlagYearly As String, sOrg_ID As String
Dim sMajor_ID As String, sOrg_Center As String
Dim sYear As String, sFlagYearly As String
Dim errCode As Long, lngResultRow As Long

sMachine = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NO))
sFlagYearly = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_FLAG_YEARLY))


If Not Validate_Data Then GoTo BEFORE_EXIT

If optA.value Then   'อนุมัติ
   If MsgBox("ต้องการแก้ไข หรือไม่ ?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmApprove_ToDB(gMajorStatus.MAJOR_STATUS_APP_CODE, "อนุมัติ") Then GoTo BEFORE_EXIT
   
ElseIf optD.value Then 'ไม่อนุมัติ
   If MsgBox("ต้องการแก้ไข หรือไม่ ?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmApprove_ToDB(gMajorStatus.MAJOR_STATUS_NO_APP_CODE, "ไม่อนุมัติ") Then GoTo BEFORE_EXIT
   
ElseIf optX.value Then 'ยกเลิกอนุมัติ
   If MsgBox("ต้องการแก้ไข หรือไม่ ?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmApprove_ToDB(gMajorStatus.MAJOR_STATUS_CANCEL_CODE, "ยกเลิกอนุมัติ") Then GoTo BEFORE_EXIT
   
ElseIf optW.value Then 'รออนุมัติ
   If MsgBox("ต้องการแก้ไข หรือไม่ ?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmApprove_ToDB(gMajorStatus.MAJOR_STATUS_WAIT_CODE, "รออนุมัติ") Then GoTo BEFORE_EXIT
   
End If

sYear = Trim$(lblYear.Caption)
'Call SplitOrg_Tag(sORG_ID, sOrg_Center)
mFlagYearly = "A"

'If Not LoadData_Plan(ErrCode, mFlagYearly, sYear, sORG_ID) Then GoTo BEFORE_EXIT
If Not GetPlanRepairAppr Then GoTo BEFORE_EXIT

Call Chk_Enable_Master(errCode)

If grdEX_Plan.ItemCount > 0 Then
   lngResultRow = FindCurrentRow(sMachine, sFlagYearly)
   If lngResultRow <> 0 Then
      grdEX_Plan.row = lngResultRow
   Else
      grdEX_Plan.row = 1
   End If
End If
Call FillData
'Call SumPrice_Est
If errCode <> ERR_CODE_NO_DATA Then
   mLock.UnlockUI
   If grdEX_Plan.Enabled Then grdEX_Plan.SetFocus
End If
Call EnableFrame

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function FindCurrentRow(ByVal sDoh_No As String, ByVal sFlagYearly As String) As Long
On Error GoTo ErrHandle
Dim i As Long

FindCurrentRow = 0

For i = 1 To mCArray_Plan.ItemCount
   If Trim$(sDoh_No) = Trim$(mCArray_Plan.data(i, CONST_DOH_NO)) And _
      Trim$(sFlagYearly) = Trim$(mCArray_Plan.data(i, CONST_FLAG_YEARLY)) Then
      FindCurrentRow = i
      Exit For
   End If
Next

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindCurrentRow")
   err.Raise gErrhandler.LastErrNo, "FindCurrentRow", gErrhandler.LastErrMsg
End Function

Private Function ConfirmApprove_ToDB(ByVal sStatus As String, ByVal sMsg As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long, lngCount As Long
Dim in_BUDGET_YEAR As String, in_ORG_ID As String
Dim in_MAJOR_ID As String, in_FLAG_YEARLY As String
Dim in_STATUS As String, in_APPROVE_DATE As String
Dim in_FLAG_OWNER_REPAIR As String, in_ORG_ID_REPAIR As String
Dim in_BUDGET_REPAIR As String, in_BUDGET_PART As String
Dim in_CANCEL_DATE As String, in_CANCEL_REMARK As String
Dim in_INCREASE_AGE As String

Dim sData As String, sOrg_Center As String
Dim sThaiDetail As String
Dim mServiceName As String

ConfirmApprove_ToDB = False
sMsg = "ไม่สามารถ" & sMsg & "ได้"

in_BUDGET_YEAR = Trim$(txtYear.Text)
'Call SplitOrg_Tag(in_ORG_ID, sOrg_Center)
in_MAJOR_ID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MAJOR_ID))
in_FLAG_YEARLY = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_FLAG_YEARLY))
in_INCREASE_AGE = Trim$(txtEcoLife.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "MAJOR_ID", in_MAJOR_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PLAN_APPR_ID", PlanApprID) Then GoTo BEFORE_EXIT

   If optOwnerOrg.value Then
      in_FLAG_OWNER_REPAIR = FLAG_Y
      in_ORG_ID_REPAIR = lblOwnerOrg.tag
   Else
      in_FLAG_OWNER_REPAIR = FLAG_N
      in_ORG_ID_REPAIR = MskAddress.tag
   End If
   
   
If optW.value Then  'รออนุมัติ
   in_STATUS = gMajorStatus.MAJOR_STATUS_WAIT_CODE
   If Not SASDAddVar(gSASc, pSASD, "STATUS", in_STATUS) Then GoTo BEFORE_EXIT
   
ElseIf optA.value Then 'อนุมัติ
   in_STATUS = gMajorStatus.MAJOR_STATUS_APP_CODE
   in_BUDGET_REPAIR = Format_Number(Trim$(txtBudget_Repair.Text), 2, False)
   in_BUDGET_PART = Format_Number(Trim$(txtBudget_Part.Text), 2, False)

   If Not SASDAddVar(gSASc, pSASD, "STATUS", in_STATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_REPAIR", in_BUDGET_REPAIR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_PART", in_BUDGET_PART) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_OWNER_REPAIR", in_FLAG_OWNER_REPAIR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID_REPAIR", in_ORG_ID_REPAIR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INCREASE_AGE", in_INCREASE_AGE) Then GoTo BEFORE_EXIT
   
ElseIf optD.value Then 'ไม่อนุมัติ
   in_STATUS = gMajorStatus.MAJOR_STATUS_NO_APP_CODE
   If Not SASDAddVar(gSASc, pSASD, "STATUS", in_STATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", in_APPROVE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INCREASE_AGE", in_INCREASE_AGE) Then GoTo BEFORE_EXIT
   
ElseIf optX.value Then 'ยกเลิกอนุมัติ
   in_STATUS = gMajorStatus.MAJOR_STATUS_CANCEL_CODE
   in_CANCEL_DATE = DateDMY2YMD(mskDate(1).Text)
   in_CANCEL_REMARK = Trim$(txtRemark_Cancel.Text)
   If Not SASDAddVar(gSASc, pSASD, "STATUS", in_STATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CANCEL_DATE", in_CANCEL_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CANCEL_REMARK", in_CANCEL_REMARK) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "INCREASE_AGE", in_INCREASE_AGE) Then GoTo BEFORE_EXIT

End If

If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", 1) Then GoTo BEFORE_EXIT
If Not SASDAddVar_Array(gSASc, pSASD, "MAJOR_ID", in_MAJOR_ID, 1) Then GoTo BEFORE_EXIT
If Not SASDAddVar_Array(gSASc, pSASD, "ORG_ID_REPAIR", in_ORG_ID_REPAIR, 1) Then GoTo BEFORE_EXIT

If Not modUtil.CallService(gSASc, "E5_ConfApprovePlan", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'mServiceName = "E5_ConfApprovePlan"
'If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
'   GoTo BEFORE_EXIT
'End If
'
'If rcode <= 0 Then
'   Call GetResMsg(0, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'
'If val(sData) = RET_DUPLICATE_DATA Then
'   sThaiDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   If Trim$(sThaiDetail) <> "" Then
'      sMsg = sMsg & "เนื่องจาก " & sThaiDetail
'   End If
'   Call GetResMsg(0, sMsg, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sThaiDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

ConfirmApprove_ToDB = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmApprove_ToDB")
   err.Raise gErrhandler.LastErrNo, "ConfirmApprove_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Validate_Data = False

If optA.value Then   'อนุมัติ
   If Not Validate_Approve Then GoTo BEFORE_EXIT
ElseIf optD.value Then 'ไม่อนุมัติ
   If Not Validate_DisApprove Then GoTo BEFORE_EXIT
ElseIf optX.value Then 'ยกเลิกอนุมัติ
   If Not Validate_CancelApprove Then GoTo BEFORE_EXIT
End If

Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function Validate_Approve() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
  
Validate_Approve = False

If Not optOtherOrg.value And Not optOwnerOrg.value Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "หน่วยงานซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

If optOtherOrg.value Then
  
   If MskAddress.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
      MskAddress.Text = sOrgCode & "-" & sOrgSubCode
   End If
   If Not Validate_MskOrgAddress(MskAddress, True, "ให้หน่วยงานอื่นซ่อม") Then
      mLock.UnlockUI
      If MskAddress.Enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(MskAddress, "ให้หน่วยงานอื่นซ่อม") Then
         mLock.UnlockUI
         If MskAddress.Enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      End If
      
   End If
   
End If

If Trim$(txtBudget_Repair.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "งบประมาณค่าจ้างซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtBudget_Repair.Enabled Then txtBudget_Repair.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not CheckNumberFloating(txtBudget_Repair.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "งบประมาณค่าจ้างซ่อม", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudget_Repair.Enabled Then txtBudget_Repair.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtBudget_Part.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "งบประมาณค่าอะไหล่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtBudget_Part.Enabled Then txtBudget_Part.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not CheckNumberFloating(txtBudget_Part.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "งบประมาณค่าอะไหล่", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudget_Part.Enabled Then txtBudget_Part.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtEcoLife.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, lblEcoLife.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtEcoLife.Enabled Then txtEcoLife.SetFocus
   GoTo BEFORE_EXIT
End If

Validate_Approve = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Approve")
   err.Raise gErrhandler.LastErrNo, "Validate_Approve", gErrhandler.LastErrMsg
End Function

Private Function Validate_DisApprove() As Boolean
On Error GoTo ErrHandle

   Dim sOrgCode As String, sOrgSubCode As String
   
   Validate_DisApprove = False
   
   If Trim$(txtEcoLife.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEcoLife.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEcoLife.Enabled Then txtEcoLife.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_DisApprove = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DisApprove")
   err.Raise gErrhandler.LastErrNo, "Validate_DisApprove", gErrhandler.LastErrMsg
End Function

Private Function Validate_CancelApprove() As Boolean
On Error GoTo ErrHandle

   Dim sOrgCode As String, sOrgSubCode As String
   
   Validate_CancelApprove = False
   
   If Not Validate_Date_MaskEd(mskDate(1), "วันที่ยกเลิกอนุมัติ", False) Then
      mLock.UnlockUI
      If mskDate(1).Visible And mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEcoLife.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEcoLife.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEcoLife.Enabled Then txtEcoLife.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_CancelApprove = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_CancelApprove")
   err.Raise gErrhandler.LastErrNo, "Validate_CancelApprove", gErrhandler.LastErrMsg
End Function

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   mLock.UnlockUI
   If mskDate(Index).Enabled Then mskDate(Index).SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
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
   
   Call ShowPopUpOrg_Addresss(MskAddress)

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

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = mID$(pData, 1, 3)
sOrgSubCode = mID$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
Dim sCheck_ORG_ID As String, sCheckOrg_Center As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtOtherName.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSASc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSASc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

'Call SplitOrg_Tag(sCheck_ORG_ID, sCheckOrg_Center)
'
'If val(sCheck_ORG_ID) = val(pData(0)) Then
'   Call MsgBox("ไม่สามารถให้หน่วยงานต้นสังกัดซ่อมได้", vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'End If

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtOtherName.Text = pData(1)
txtOtherName.tag = pData(2)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gAMPHUR_LEVEL = FLAG_N
frm.gCase = gConstCaseE5_EMSS503
frm.gStatus = FLAG_Y

frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gOrg_ID
   txtOtherName.Text = frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim errCode As Long
Dim mClsReport As clsReport
Dim sDateTime As String
Dim mCArryAllDetail As CGrdArray
 
   Set mCArryAllDetail = New CGrdArray
   Call mCArryAllDetail.init(CONST_COL_COUNT_D)
   Call mClsPlan_D.ActionAllData(mCArryAllDetail)
 
    sDateTime = GetServerUserDate
   
   If Not GetPlanRepairAppr(CONST_SERVICE_OPTION_PRINT) Then
      GoTo BEFORE_EXIT
   End If
   
    Set mClsReport = New clsRptEMSF503
'************** load form preview *******************
    Load frmPreview
    mClsReport.CGridArrayIndex = 0    ' master
    Set mClsReport.CGridArray = mCArray_PlanPrint

    mClsReport.CGridArrayIndex = 1    ' All Detail
    Set mClsReport.CGridArray = mCArryAllDetail
   
    Set mClsReport.VSPrinter = frmPreview.mSVSP
    
    Call mClsReport.AddParam(Format_OrgAddress(gUser.ORG_FULLCODE) & " : " & gUser.ORG_NAME, "ORG_code_and_name")
    Call mClsReport.AddParam(sDateTime, "DATE_TIME")
    
   Call mClsReport.AddParam(ReportName, "ReportName")
   Call mClsReport.AddParam(ReportPos, "ReportPos")
   Call mClsReport.AddParam(ReportDate, "ReportDate")
   Call mClsReport.AddParam(AuditName, "AuditName")
   Call mClsReport.AddParam(AuditPos, "AuditPos")
   Call mClsReport.AddParam(AuditDate, "AuditDate")
   Call mClsReport.AddParam(ApprName, "ApprName")
   Call mClsReport.AddParam(ApprPos, "ApprPos")
   Call mClsReport.AddParam(ApprDate, "ApprDate")
    
    Call mClsReport.AddParam(txtYear.Text, "YEAR_REPORT")
'************* Preview Report *********************
   If Not mClsReport.Previews(errCode) Then GoTo BEFORE_EXIT
'************** Show Report ************************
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mblnAllOrg As Boolean
   If Not Chk_Org(mblnAllOrg) Then
      Call MsgBox("หน่วยงานนี้ไม่สามารถค้นหาได้", vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
'   Call ShowPopUp(mblnAllOrg)
      
   Dim frm As frmEMSS503s
   Set frm = New frmEMSS503s
   cmdEquip.Enabled = False
   Load frm
   frm.show vbModal
   If frm.FlagCheck Then
      optW.value = True
      Call SetOption(gMajorStatus.MAJOR_STATUS_WAIT_CODE)
      fraA.Visible = False
      fraX.Visible = False
      
      PlanApprID = frm.PlanApprID
      BudgetYear = frm.BudgetYear
      Period = frm.Period
   
      If val(Period) > 0 Then
         Period = frm.Period
      Else
         Period = ""
      End If
      
      TypeYear = frm.FlagApprYear
      If Not GetPlanRepairAppr Then GoTo BEFORE_EXIT
      
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetControl(False)
      Call SetNameMode(False)
      
         If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
            cmdEquip.Enabled = True
         Else
            cmdEquip.Enabled = False
         End If
         
      fraUIT1.Enabled = True
      
      If optA.value = True Then
         cmdPrint.Visible = True
         cmdPrintDetail.Visible = True
      Else
         cmdPrint.Visible = False
         cmdPrintDetail.Visible = False
      End If
      
      Call FillData
      
      If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
         cmdAdd.Enabled = False
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      End If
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

Private Function GetPlanRepairAppr(Optional ByVal sOption As String = "") As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim lngSout As Long
   Dim summary As Double
   Dim Rowcount As Long
   Dim sData As String, sGetValue As String
   Dim pData() As String
   Dim pSummary() As String
   Dim sFlag As String, sMskDate As String
   Dim sUsrCreate As String, sUsrCreateDate As String
   Dim sUsrUpdate As String, sUsrUpdateDate As String
   Dim i As Long
   Dim mServiceName As String
   Dim mLastDohNo As String
   GetPlanRepairAppr = False
   
   If sOption = "" Then
      mCArray_Plan.Clear
      mCArray_Plan_D.Clear
      mCGridEx_Plan.Rebind
      mCGridEx_Plan_D.Rebind
   End If
   
   mCArray_PlanPrint.Clear
   
   If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
   Set mClsPlan_D = New clsPlan
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", BudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PLAN_APPR_ID", PlanApprID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E5_GetPlanRepairAppr", pSASD, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(lngSout, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Select Case SASDGetValue(gSASc, lngSout, "FLAG_APPR_YEARLY")
      Case "Y"
         optY.value = True
         optN.value = False
      Case "N"
         optY.value = False
         optN.value = True
   End Select
   
   txtYear.Text = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   
   If SASDGetValue(gSASc, lngSout, "PERIOD") = "0" Then
      txtNum.Text = ""
   Else
      txtNum.Text = SASDGetValue(gSASc, lngSout, "PERIOD")
   End If

   If optW.value = True Then
      FlagStatus = gMajorStatus.MAJOR_STATUS_WAIT_CODE
   ElseIf optA.value = True Then
      FlagStatus = gMajorStatus.MAJOR_STATUS_APP_CODE
   ElseIf optD.value = True Then
      FlagStatus = gMajorStatus.MAJOR_STATUS_NO_APP_CODE
   ElseIf optX.value = True Then
      FlagStatus = gMajorStatus.MAJOR_STATUS_CANCEL_CODE
   End If
   
mLastDohNo = ""
summary = 0
For i = 0 To Rowcount - 1
   Call GetData_Array(gSASc, pData, lngSout, i)
   
   If sOption = "" Then
      If FlagStatus = pData(CONST_STATUS) Then
      
         If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
            If pData(CONST_ORG_ID_PLAN) = gUser.ORG_ID Then
               mCArray_Plan.Add pData
               mLastDohNo = pData(CONST_ORG_CODE_SCODE_PLAN)
               summary = summary + UnFormat_Number(pData(CONST_TOTAL))
            End If
         Else
            ReDim pSummary(CONST_COL_COUNT - 1) As String
            If mLastDohNo <> pData(CONST_ORG_CODE_SCODE_PLAN) And mLastDohNo <> "" Then
               pSummary(CONST_ORG_CODE_SCODE_PLAN) = mLastDohNo
               pSummary(CONST_EXCEED_NAME) = "รวม"
               pSummary(CONST_TOTAL) = Format_Number(summary & "", 2, True)
               mCArray_Plan.Add pSummary
               summary = 0
            End If
            mCArray_Plan.Add pData
            mLastDohNo = pData(CONST_ORG_CODE_SCODE_PLAN)
            summary = summary + UnFormat_Number(pData(CONST_TOTAL))
         End If
      End If
      
      If i = Rowcount - 1 And Rowcount > 0 Then
         ReDim pSummary(CONST_COL_COUNT - 1) As String
         pSummary(CONST_ORG_CODE_SCODE_PLAN) = mLastDohNo
         pSummary(CONST_EXCEED_NAME) = "รวม"
         pSummary(CONST_TOTAL) = Format_Number(summary & "", 2, True)
         mCArray_Plan.Add pSummary
         summary = 0
      End If
      
   ElseIf sOption = CONST_SERVICE_OPTION_PRINT Then
      If pData(CONST_STATUS) = gMajorStatus.MAJOR_STATUS_APP_CODE Or pData(CONST_STATUS) = gMajorStatus.MAJOR_STATUS_CANCEL_CODE Then
      
         If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
            If pData(CONST_ORG_ID_PLAN) = gUser.ORG_ID Then
               mCArray_PlanPrint.Add pData
               mLastDohNo = pData(CONST_ORG_CODE_SCODE_PLAN)
               summary = summary + UnFormat_Number(pData(CONST_TOTAL))
            End If
         Else
            ReDim pSummary(CONST_COL_COUNT - 1) As String
            If mLastDohNo <> pData(CONST_ORG_CODE_SCODE_PLAN) And mLastDohNo <> "" Then
               pSummary(CONST_ORG_CODE_SCODE_PLAN) = mLastDohNo
               pSummary(CONST_EXCEED_NAME) = "รวม"
               pSummary(CONST_TOTAL) = Format_Number(summary & "", 2, True)
               mCArray_PlanPrint.Add pSummary
               summary = 0
            End If
            mCArray_PlanPrint.Add pData
            mLastDohNo = pData(CONST_ORG_CODE_SCODE_PLAN)
            summary = summary + UnFormat_Number(pData(CONST_TOTAL))
         End If
      End If
      
      If i = Rowcount - 1 And Rowcount > 0 Then
         ReDim pSummary(CONST_COL_COUNT - 1) As String
         pSummary(CONST_ORG_CODE_SCODE_PLAN) = mLastDohNo
         pSummary(CONST_EXCEED_NAME) = "รวม"
         pSummary(CONST_TOTAL) = Format_Number(summary & "", 2, True)
         mCArray_PlanPrint.Add pSummary
         summary = 0
      End If
   End If
Next i

If sOption = "" Then
   mCGridEx_Plan_D.DataClear
   Call LoadClass_Plan_D(gSASc, lngSout)
   
   mCGridEx_Plan.Rebind
   
   If TypeYear = FLAG_Y_NAME Then
      optY.value = True
   ElseIf TypeYear = FLAG_N_NAME Then
      optN.value = True
   End If
   
   
   cboApprReportName.Text = SASDGetValue(gSASc, lngSout, "APPR_REPORT_NAME")
   txtApprReportPos.Text = SASDGetValue(gSASc, lngSout, "APPR_REPORT_POS")
   sData = SASDGetValue(gSASc, lngSout, "APPR_REPORT_DATE")
   mskDate(2).Text = SmartIIf(sData = "", gConstMskDate, ThaiDate(sData))
   
   cboApprAuditName.Text = SASDGetValue(gSASc, lngSout, "APPR_AUDIT_NAME")
   txtApprAuditPos.Text = SASDGetValue(gSASc, lngSout, "APPR_AUDIT_POS")
   sData = SASDGetValue(gSASc, lngSout, "APPR_AUDIT_DATE")
   mskDate(3).Text = SmartIIf(sData = "", gConstMskDate, ThaiDate(sData))
   
   cboApprName.Text = SASDGetValue(gSASc, lngSout, "APPR_NAME")
   txtApprPos.Text = SASDGetValue(gSASc, lngSout, "APPR_POS")
   sData = SASDGetValue(gSASc, lngSout, "APPR_DATE")
   mskDate(4).Text = SmartIIf(sData = "", gConstMskDate, ThaiDate(sData))
End If

GetPlanRepairAppr = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPlanRepairAppr")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'Private Sub ShowPopUp(ByVal mblnAllOrg As Boolean)
'On Error GoTo ErrHandle
'Dim Frm As frmEMSS501s
'Dim sORG_ID As String
'Dim sOrg_Code As String
'Dim sOrg_name As String
'Dim sOrg_Center As String
'Dim sYear As String
'Dim sMajor_ID As String
'Dim mFlagYearly As String
'Dim ErrCode As Long
'Set Frm = New frmEMSS501s
'Frm.gAllOrg = mblnAllOrg
'Frm.gOrg_Code = gUser.ORG_CODE & "-" & gUser.Org_SubCode
'Frm.gOrg_Name = gUser.ORG_NAME
'Frm.gOrg_ID = gUser.ORG_ID
'Load Frm
'Frm.show vbModal
'If Frm.gConfirm Then
'   sORG_ID = Frm.gOrg_ID
'   sOrg_Code = Frm.gOrg_Code
'   sOrg_name = Frm.gOrg_Name
'   sOrg_Center = Frm.gOrg_Center
'   sYear = Frm.gYear
''   lblOrg_Code.Caption = sOrg_Code & " : " & sOrg_name
'   Call SetOrg_Tag(sORG_ID, sOrg_Center)
'   mFlagYearly = "A"
'   Unload Frm
'   Me.MousePointer = 11
'   Screen.MousePointer = 11
'   If Not LoadData_Plan(ErrCode, mFlagYearly, sYear, sORG_ID) Then GoTo BEFORE_EXIT
''   lblOwnerOrg.Caption = Trim$(lblOrg_Code.Caption)
''   lblOwnerOrg.tag = Trim$(lblOrg_Code.tag)
'   Call Chk_Enable_Master(ErrCode)
'   If grdEX_Plan.ItemCount > 0 Then grdEX_Plan.Row = 1
'   Call FillData
'   Call SumPrice_Est
'   If ErrCode <> ERR_CODE_NO_DATA Then
'      lblYear.Caption = sYear
'      mLock.UnlockUI
'      If grdEX_Plan.enabled Then grdEX_Plan.SetFocus
'   Else
'      mLock.UnlockUI
'      If Not optW.enabled Then optW.enabled = True
'      optW.value = True
'   End If
'   Call EnableFrame
'Else
'   Unload Frm
'End If
'
'BEFORE_EXIT:
'   Me.MousePointer = 0
'   Screen.MousePointer = 0
'   If Not Frm Is Nothing Then Set Frm = Nothing
'   Exit Sub
'ErrHandle:
'   Me.MousePointer = 0
'   Screen.MousePointer = 0
'   If Not Frm Is Nothing Then Set Frm = Nothing
'   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUp")
'   err.Raise gErrhandler.LastErrNo, "ShowPopUp", gErrhandler.LastErrMsg
'End Sub

Private Sub FillData()
On Error GoTo ErrHandle
Dim sMachine As String, sMachineID As String
Dim sMajor_ID As String
Dim sDate As String

If mCArray_Plan.ItemCount > 0 Then

   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NO)) <> "" Then
   
      sMachine = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NO))
      sMachineID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_ID))
      txtMachine.Text = sMachine
      txtMachine.tag = sMachineID
      txtMachineName.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NAME))
      txtBudget_Repair.Text = Format_Number(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_BUDGET_REPAIR), 2, True)
      txtBudget_Part.Text = Format_Number(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_BUDGET_PART), 2, True)
      
      
      If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_FLAG_OWNER_REPAIR)) = FLAG_Y Then
         optOwnerOrg.value = True: optOtherOrg.value = False
         MskAddress.Text = gConstOrgAddressFormat: txtOtherName.Text = ""
         MskAddress.tag = ""
      ElseIf Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_FLAG_OWNER_REPAIR)) = FLAG_N Then
         optOwnerOrg.value = False: optOtherOrg.value = True
         MskAddress.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_ORG_CODE_SCODE_REPAIR))
         MskAddress.tag = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_ORG_ID_REPAIR))
         txtOtherName.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_ORG_NAME_REPAIR))
         MskAddress.tag = ""
      Else
         optOwnerOrg.value = False: optOtherOrg.value = False
         MskAddress.Text = gConstOrgAddressFormat: txtOtherName.Text = ""
         MskAddress.tag = ""
      End If
      txtEst_Repair.Text = Format_Number(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EST_REPAIR_EXPENSE), 2, True)
      txtEst_Part.Text = Format_Number(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EST_PART_EXPENSE), 2, True)
      
      sDate = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_CANCEL_DATE))
      If Trim$(sDate) <> "" Then mskDate(1).Text = sDate Else mskDate(1).Text = gConstMskDate
      txtRemark_Cancel.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_CANCEL_REMARK))
      txtUsrCreate.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_APP_CREATE_USER))
      txtUsrCreateDate.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_APP_CREATE_DATETIME))
      
      txtEcoLife.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_INCREASE_AGE))
      If Trim(txtEcoLife.Text) = "" Then
         txtEcoLife.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_ECO_LIFE_DOH))
      End If
      
      If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_STATUS)) = gMajorStatus.MAJOR_STATUS_APP_CODE Then ' A อนุมัติ
         optA.Enabled = True: optW.Enabled = True
         optD.Enabled = True: optX.Enabled = True
         mLock.UnlockUI
         optA.value = True
         mLock.LockUI
         
      ElseIf Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_STATUS)) = gMajorStatus.MAJOR_STATUS_NO_APP_CODE Then ' D ไม่อนุมัติ
         optA.Enabled = True: optW.Enabled = True
   '      optD.enabled = True: optX.enabled = False
         optD.Enabled = True: optX.Enabled = True
         mLock.UnlockUI
         optD.value = True
         mLock.LockUI
      ElseIf Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_STATUS)) = gMajorStatus.MAJOR_STATUS_CANCEL_CODE Then ' X ยกเลิกอนุมัติ
         optA.Enabled = True: optW.Enabled = True
   '      optD.enabled = False: optX.enabled = True
         optD.Enabled = True: optX.Enabled = True
         mLock.UnlockUI
         optX.value = True
         mLock.LockUI
      Else   ' W รออนุมัติ
         optA.Enabled = True: optW.Enabled = True
   '      optD.enabled = True: optX.enabled = False
         optD.Enabled = True: optX.Enabled = True
         mLock.UnlockUI
         optW.value = True
         mLock.LockUI
      End If
      
      cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
      lblOwnerOrg.Caption = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_OWNER_ORG_NAME))
      lblOwnerOrg.tag = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_OWNER_ORG_ID))
      sMajor_ID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MAJOR_ID))
      Call Make_Action_Plan_D(sMajor_ID)
   Else
      Call ClearData_Detail
      cmdApprove.Enabled = False
   End If
   Call SumPrice_Est
Else
   Call ClearData_Detail
   cmdApprove.Enabled = False
   lblTotal.Caption = ""
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub Make_Action_Plan_D(ByVal sMajor_ID As String)
On Error GoTo ErrHandle

   mCArray_Plan_D.Clear
   mCGridEx_Plan_D.Rebind
   Call mClsPlan_D.ActionData(sMajor_ID, mCArray_Plan_D)
   mCGridEx_Plan_D.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Make_Action_Plan_D")
   err.Raise gErrhandler.LastErrNo, "Make_Action_Plan_D", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData_Detail()
On Error GoTo ErrHandle
   If txtMachine.Enabled And txtMachine.Visible Then txtMachine.Text = ""
   If txtMachine.Enabled And txtMachine.Visible Then txtMachine.tag = ""
   If txtMachineName.Enabled And txtMachineName.Visible Then txtMachineName.Text = ""
   If txtBudget_Repair.Enabled And txtBudget_Repair.Visible Then txtBudget_Repair.Text = ""
   If txtBudget_Part.Enabled And txtBudget_Part.Visible Then txtBudget_Part.Text = ""
   If lblTotal.Enabled And lblTotal.Visible Then lblTotal.Caption = ""
   If mskDate(1).Enabled And mskDate(1).Visible Then mskDate(1).Text = gConstMskDate
   If MskAddress.Enabled And MskAddress.Visible Then MskAddress.Text = gConstOrgAddressFormat
   If MskAddress.Enabled And MskAddress.Visible Then MskAddress.tag = ""
   If txtOtherName.Enabled And txtOtherName.Visible Then txtOtherName.Text = ""
   If txtEst_Repair.Enabled And txtEst_Repair.Visible Then txtEst_Repair.Text = ""
   If txtEst_Part.Enabled And txtEst_Part.Visible Then txtEst_Part.Text = ""
   If txtRemark_Cancel.Enabled And txtRemark_Cancel.Visible Then txtRemark_Cancel.Text = ""
   If txtUsrCreate.Enabled And txtUsrCreate.Visible Then txtUsrCreate.Text = ""
   If txtUsrCreateDate.Enabled And txtUsrCreateDate.Visible Then txtUsrCreateDate.Text = ""
   
   mCArray_Plan_D.Clear
   mCGridEx_Plan_D.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Master(ByVal errCode As Long)
On Error GoTo ErrHandle

If errCode = ERR_CODE_NO_DATA Or errCode = RET_DATA_NOT_FOUND Then
   cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   cmdApprove.Enabled = False
   cmdPrint.Enabled = False
   cmdSearch.Visible = True
   cmdPrint.Visible = False
   fraUIT1.Enabled = False
Else
   cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
   cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   cmdPrint.Visible = True
   'cmdPrint.Enabled = True
   cmdSearch.Visible = True
   cmdApprove.Enabled = False
   fraUIT1.Enabled = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

'Private Function LoadData_Plan(ByRef ErrCode As Long, ByVal sFlagYearly As String, ByVal sYear As String, ByVal sORG_ID As String) As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim Rowcount As Long
'Dim sData As String, sGetValue As String
'Dim pData() As String
'Dim sFlag As String, sMskDate As String
'Dim sUsrCreate As String, sUsrCreateDate As String
'Dim sUsrUpdate As String, sUsrUpdateDate As String
'Dim i As Long
'Dim mServiceName As String
'LoadData_Plan = False
'mCArray_Plan.Clear
'mCArray_Plan_D.Clear
'If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
'Set mClsPlan_D = New clsPlan
'
'pSASD = gSASc.SASDAlloc
'If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", sFlagYearly) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
'
'mServiceName = "E5_GetPlanRepair"
'If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
'   GoTo BEFORE_EXIT
'End If
'
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) = RET_DATA_NOT_FOUND Then
'   mCGridEx_Plan.Rebind
'   mCGridEx_Plan_D.Rebind
'   LoadData_Plan = True
'   ErrCode = ERR_CODE_NO_DATA
'   Call GetResMsg(0, GetMsg(No_Data_Found, "แผนซ่อมปรับปรุงสภาพ"), , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
'
'lblYear.tag = SASDGetValue(gSASc, rcode, "PLAN_MAJOR_ID")
''sUsrCreate = SASDGetValue(gSASc, rcode, "CREATE_USER")
''sUsrCreateDate = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
''sUsrUpdate = SASDGetValue(gSASc, rcode, "UPDATE_USER")
''sUsrUpdateDate = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
''txtUsrCreate.Text = sUsrCreate
''txtUsrCreateDate.Text = ThaiDate(sUsrCreateDate)
''txtUsrUpdate.Text = sUsrUpdate
''txtUsrUpdateDate.Text = ThaiDate(sUsrUpdateDate)
'
'sData = gSASc.SASDGetValue(rcode, ROW_COUNT)
'Rowcount = val(sData)
'ReDim pData(CONST_COL_COUNT - 1) As String
'
'For i = 0 To Rowcount - 1
'   Call GetData_Array(gSASc, pData, rcode, i)
'   mCArray_Plan.Add pData
'Next
'
'Call LoadClass_Plan_D(gSASc, rcode)
'
'mCGridEx_Plan.Rebind
'LoadData_Plan = True
'
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Plan")
'   err.Raise gErrhandler.LastErrNo, "LoadData_Plan", gErrhandler.LastErrMsg
'End Function

Private Sub LoadClass_Plan_D(ByRef mSASc As SASc5CLI.SASc_5, ByVal rcode As Long)
On Error GoTo ErrHandle
Dim sData As String
Dim Rowcount As Long, i As Long
ReDim pData(CONST_COL_COUNT_D - 1) As String

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_D")
Rowcount = val(sData)

For i = 0 To Rowcount - 1

   pData(CONST_EQ_SYSTEM_CODE_D) = SASDGetValue_Array(mSASc, rcode, "EQ_SYSTEM_CODE_D", i)
   pData(CONST_REPAIR_D) = gConstREPAIR_VALUE
   pData(CONST_EQ_SYSTEM_ID_D) = SASDGetValue_Array(mSASc, rcode, "EQ_SYSTEM_ID_D", i)
   pData(CONST_MAJOR_ID_D) = SASDGetValue_Array(mSASc, rcode, "MAJOR_ID_D", i)
   mClsPlan_D.AddData pData
   
Next

BEFORE_EXIT:

   Exit Sub
ErrHandle:

   Call gErrhandler.LogError(MODULE_NAME, "LoadClass_Plan_D")
   err.Raise gErrhandler.LastErrNo, "LoadClass_Plan_D", gErrhandler.LastErrMsg
End Sub

Private Sub GetData_Array(ByRef mSASc As SASc5CLI.SASc_5, ByRef pData() As String, ByVal rcode As Long, ByVal i As Long)
On Error GoTo ErrHandle
Dim sGetValue As String

      pData(CONST_FLAG_YEARLY) = SASDGetValue_Array(mSASc, rcode, "FLAG_YEARLY", i)
      If Trim$(pData(CONST_FLAG_YEARLY)) = FLAG_Y Then
         pData(CONST_FLAG_YEARLY_NAME) = gConstFLAG_YEARLY_Y
      ElseIf Trim$(pData(CONST_FLAG_YEARLY)) = FLAG_N Then
         pData(CONST_FLAG_YEARLY_NAME) = gConstFLAG_YEARLY_N
      Else
         pData(CONST_FLAG_YEARLY_NAME) = ""
      End If
   
      pData(CONST_STATUS) = SASDGetValue_Array(mSASc, rcode, "STATUS", i)
      pData(CONST_STATUS_NAME) = SASDGetValue_Array(mSASc, rcode, "STATUS_DESC", i)

      pData(CONST_EQ_ORDER) = SASDGetValue_Array(mSASc, rcode, "EQ_ORDER", i)
      pData(CONST_DOH_NO) = SASDGetValue_Array(mSASc, rcode, "DOH_NO", i)
      pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
      pData(CONST_DOH_NAME) = SASDGetValue_Array(mSASc, rcode, "DOH_NAME", i)
      sGetValue = SASDGetValue_Array(mSASc, rcode, "EQ_MAKE_NAME", i)
      pData(CONST_EQ_MAKE_NAME_MODEL_NAME) = sGetValue & "/" & SASDGetValue_Array(mSASc, rcode, "EQ_MODEL_NAME", i)
      pData(CONST_OWNER_ORG_CODE_SCODE) = SASDGetValue_Array(mSASc, rcode, "OWNER_ORG_CODE_SCODE", i)
      pData(CONST_OWNER_ORG_CODE_SCODE) = Format_OrgAddress(pData(CONST_OWNER_ORG_CODE_SCODE), True)
      
      pData(CONST_ORG_CODE_SCODE_PLAN) = SASDGetValue_Array(mSASc, rcode, "ORG_CODE_SCODE_PLAN", i)
      If pData(CONST_ORG_CODE_SCODE_PLAN) <> "" Then
         pData(CONST_ORG_CODE_SCODE_PLAN) = Format_OrgAddress(pData(CONST_ORG_CODE_SCODE_PLAN), True)
      End If
      pData(CONST_ORG_ID_PLAN) = SASDGetValue_Array(mSASc, rcode, "ORG_ID_PLAN", i)
      
      pData(CONST_METER) = Format_Meter(SASDGetValue_Array(mSASc, rcode, "METER", i))
      pData(CONST_EXCEED) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EXCEED", i), 0, False)
      If val(Trim$(pData(CONST_EXCEED))) > 0 Then
         pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_Y
      Else
         pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_N
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH10", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH10) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH10) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH11", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH11) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH11) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH12", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH12) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH12) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH1", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH1) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH1) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH2", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH2) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH2) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH3", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH3) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH3) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH4", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH4) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH4) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH5", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH5) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH5) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH6", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH6) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH6) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH7", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH7) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH7) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH8", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH8) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH8) = ""
      End If
   
      sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH9", i)
      If Trim$(sGetValue) = FLAG_Y Then
         pData(CONST_MONTH9) = gConstREPAIR_VALUE
      ElseIf Trim$(sGetValue) = FLAG_N Then
         pData(CONST_MONTH9) = ""
      End If
   
      pData(CONST_EFFORT) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EFFORT", i), 0, True)
      pData(CONST_EST_REPAIR_EXPENSE) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EST_REPAIR_EXPENSE", i), 2, True)
      pData(CONST_EST_PART_EXPENSE) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EST_PART_EXPENSE", i), 2, True)
      pData(CONST_TOTAL) = val(Format_Number(pData(CONST_EST_REPAIR_EXPENSE), 2, False)) + val(Format_Number(pData(CONST_EST_PART_EXPENSE), 2, False))
      pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, True)
      pData(CONST_REMARK_REQ) = SASDGetValue_Array(mSASc, rcode, "REMARK_REQ", i)
      pData(CONST_DOH_ID) = SASDGetValue_Array(mSASc, rcode, "DOH_ID", i)
      pData(CONST_MAJOR_ID) = SASDGetValue_Array(mSASc, rcode, "MAJOR_ID", i)
      pData(CONST_OWNER_ORG_ID) = SASDGetValue_Array(mSASc, rcode, "OWNER_ORG_ID", i)
      pData(CONST_REQ_CREATE_USER) = SASDGetValue_Array(mSASc, rcode, "REQ_CREATE_USER", i)
      pData(CONST_REQ_CREATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "REQ_CREATE_DATETIME", i))
      pData(CONST_REQ_UPDATE_USER) = SASDGetValue_Array(mSASc, rcode, "REQ_UPDATE_USER", i)
      pData(CONST_REQ_UPDATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "REQ_UPDATE_DATETIME", i))
      pData(CONST_APPROVE_DATE) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "APPROVE_DATE", i), True)
      pData(CONST_FLAG_OWNER_REPAIR) = SASDGetValue_Array(mSASc, rcode, "FLAG_OWNER_REPAIR", i)
      pData(CONST_ORG_ID_REPAIR) = SASDGetValue_Array(mSASc, rcode, "ORG_ID_REPAIR", i)
      pData(CONST_ORG_CODE_SCODE_REPAIR) = SASDGetValue_Array(mSASc, rcode, "ORG_CODE_SCODE_REPAIR", i)
      If Trim$(pData(CONST_ORG_CODE_SCODE_REPAIR)) <> "" Then
         pData(CONST_ORG_CODE_SCODE_REPAIR) = Format_OrgAddress(pData(CONST_ORG_CODE_SCODE_REPAIR), True)
      End If
      pData(CONST_BUDGET_REPAIR) = Format_Number(SASDGetValue_Array(mSASc, rcode, "BUDGET_REPAIR", i), 2, True)
      pData(CONST_BUDGET_PART) = Format_Number(SASDGetValue_Array(mSASc, rcode, "BUDGET_PART", i), 2, True)
      pData(CONST_APP_CREATE_USER) = SASDGetValue_Array(mSASc, rcode, "APP_CREATE_USER", i)
      pData(CONST_APP_CREATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "APP_CREATE_DATETIME", i))
      pData(CONST_AMOUNT) = Format_Number(SASDGetValue_Array(mSASc, rcode, "AMOUNT", i), 2, True)
      pData(CONST_CANCEL_DATE) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "CANCEL_DATE", i), True)
      pData(CONST_CANCEL_REMARK) = SASDGetValue_Array(mSASc, rcode, "CANCEL_REMARK", i)
      pData(CONST_ORG_NAME_REPAIR) = SASDGetValue_Array(mSASc, rcode, "ORG_NAME_REPAIR", i)
      pData(CONST_INCREASE_AGE) = SASDGetValue_Array(mSASc, rcode, "INCREASE_AGE", i)
      pData(CONST_ECO_LIFE_DOH) = SASDGetValue_Array(mSASc, rcode, "ECO_LIFE_DOH", i)
      pData(CONST_OWNER_ORG_NAME) = pData(CONST_OWNER_ORG_CODE_SCODE) & " : " & SASDGetValue_Array(mSASc, rcode, "OWNER_ORG_NAME", i)

      pData(CONST_ReportName) = SASDGetValue(mSASc, rcode, "APPR_REPORT_NAME")
      pData(CONST_ReportPos) = SASDGetValue(mSASc, rcode, "APPR_REPORT_POS")
      pData(CONST_ReportDate) = SASDGetValue(mSASc, rcode, "APPR_REPORT_DATE")
      If pData(CONST_ReportDate) <> "" Then
         pData(CONST_ReportDate) = ThaiDate(pData(CONST_ReportDate))
      End If
      
      pData(CONST_AuditName) = SASDGetValue(mSASc, rcode, "APPR_AUDIT_NAME")
      pData(CONST_AuditPos) = SASDGetValue(mSASc, rcode, "APPR_AUDIT_POS")
      pData(CONST_AuditDate) = SASDGetValue(mSASc, rcode, "APPR_AUDIT_DATE")
      If pData(CONST_AuditDate) <> "" Then
         pData(CONST_AuditDate) = ThaiDate(pData(CONST_AuditDate))
      End If
      
      pData(CONST_ApprName) = SASDGetValue(mSASc, rcode, "APPR_NAME")
      pData(CONST_ApprPos) = SASDGetValue(mSASc, rcode, "APPR_POS")
      pData(CONST_ApprDate) = SASDGetValue(mSASc, rcode, "APPR_DATE")
      If pData(CONST_ApprDate) <> "" Then
         pData(CONST_ApprDate) = ThaiDate(pData(CONST_ApprDate))
      End If
      
    ReportName = pData(CONST_ReportName)
    ReportPos = pData(CONST_ReportPos)
    ReportDate = pData(CONST_ReportDate)
    AuditName = pData(CONST_AuditName)
    AuditPos = pData(CONST_AuditPos)
    AuditDate = pData(CONST_AuditDate)
    ApprName = pData(CONST_ApprName)
    ApprPos = pData(CONST_ApprPos)
    ApprDate = pData(CONST_ApprDate)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_Array")
   err.Raise gErrhandler.LastErrNo, "GetData_Array", gErrhandler.LastErrMsg
End Sub


Private Sub SetOrg_Tag(ByVal sOrg_ID As String, ByVal sOrg_Center As String)
On Error GoTo ErrHandle

'lblOrg_Code.tag = sOrg_ID & "|" & gUser.Org_Center

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOrg_Tag")
   err.Raise gErrhandler.LastErrNo, "SetOrg_Tag", gErrhandler.LastErrMsg
End Sub

Private Function Chk_Org(ByRef blnAllOrg As Boolean) As Boolean
On Error GoTo ErrHandle

Chk_Org = False

If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then   '     ให้ค้นหาได้ทุกหน่วยงาน
   If gUser.Org_Level = gOrgLevel.Region And gUser.ORG_TASK = gOrgTask.Support Then       'R  And S
      blnAllOrg = True
      Chk_Org = True
      GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
End If

If gUser.Org_Level = gOrgLevel.Region Then  'R
   If gUser.ORG_TASK <> gOrgTask.Maintenance Then  'M
      Chk_Org = False
      GoTo BEFORE_EXIT
   Else
      blnAllOrg = False
      Chk_Org = True
      GoTo BEFORE_EXIT
   End If
End If

If gUser.Org_Level = gOrgLevel.Province Then    ' "P"
   If gUser.ORG_TASK <> gOrgTask.Constract Then     ' "C"
      Chk_Org = False
      GoTo BEFORE_EXIT
   Else
      blnAllOrg = False
      Chk_Org = True
      GoTo BEFORE_EXIT
   End If
End If


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Org")
   err.Raise gErrhandler.LastErrNo, "Chk_Org", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
'      fraA.Visible = False: fraA.enabled = False
'      fraX.Visible = False: fraX.enabled = False
'      fraDate.Visible = False: fraDate.enabled = False
      cmdEquip.Enabled = False
      cmdApprove.Enabled = False
      cmdAdd.Enabled = False
      cmdDelete.Enabled = False
   End If
   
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

Private Sub InitGrid1()
On Error GoTo ErrHandle
Dim fmtCon As JSFmtCondition
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX_Plan, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำปี/ระหว่างปี", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความสำคัญ", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมายเลขเครื่องจักรกล", 7, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อเครื่องจักรกล", 8, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ยี่ห้อ/รุ่น", 8, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สังกัด", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลที่จัดทำ", 8, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เกินอายุ", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "10", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "11", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "12", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "1", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "2", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "3", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "4", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "5", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "6", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "7", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "8", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "9", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมประมาณราคาซ่อม", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เวลาทำการ", 5, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบประมาณค่าจ้างซ่อม", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบประมาณค่าอะไหล่", 6, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่อนุมัติ", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานที่ซ่อม", 6, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REMARK_REQ", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAJOR_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_YEARLY", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OWNER_ORG_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXCEED", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_CREATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_CREATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_UPDATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_UPDATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_OWNER_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_PART", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APP_CREATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APP_CREATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "AMOUNT", 0, jgexAlignCenter, jgexNoButton, , False) ' วงเงินซ่อมปรับปรุงสภาพ
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CANCEL_DATE", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CANCEL_REMARK", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ECO_LIFE_DOH", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "INCREASE_AGE", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OWNER_ORG_NAME", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID_PLAN", 0, jgexAlignCenter, jgexNoButton, , False)

m_TotalWidth = 40


Call CrateGrid(grdEX_Plan, m_GXColumns, m_TotalWidth)

Set mCGridEx_Plan = New CGridEX
Set mCArray_Plan = New CGrdArray
Call mCArray_Plan.init(CONST_COL_COUNT)
Set mCArray_PlanPrint = New CGrdArray
Call mCArray_PlanPrint.init(CONST_COL_COUNT)
Call mCGridEx_Plan.InitObject(grdEX_Plan, mCArray_Plan, , False)
mCGridEx_Plan.AutoSortColumn = False
mCGridEx_Plan.NotColumnResize = True

   Set fmtCon = grdEX_Plan.FmtConditions.Add(CONST_EXCEED_NAME + 1, jgexEqual, "รวม")
   fmtCon.FormatStyle.BackColor = &HD1F1F0
   fmtCon.FormatStyle.ForeColor = &HFF0000
   fmtCon.FormatStyle.FontBold = True

'Dim i As Integer
'Dim j As Integer
'Dim colNew As JSColumn
'
'   Set colNew = grdEX_Plan.Columns.Add("สถานะ", jgexText, , "") 'สถานะ
'   colNew.Width = 1000
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ความสำคัญ", jgexText, , "") 'ความสำคัญ
'   colNew.Width = 1000
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("หมายเลขเครื่องจักรกล", jgexText, , "") 'หมายเลขเครื่องจักรกล
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ยี่ห้อ", jgexText, , "") 'ยี่ห้อ
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("สังกัด", jgexText, , "") 'สังกัด
'   colNew.Width = 600
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("มิเตอร์", jgexText, , "") 'มิเตอร์
'   colNew.Width = 600
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("เกินอายุ", jgexText, , "") 'เกินอายุ
'   colNew.Width = 650
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("10", jgexText, , "")  '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("11", jgexText, , "") '11
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("12", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("1", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("2", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("3", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("4", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("5", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("6", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("7", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("8", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("9", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("เวลาทำการ", jgexText, , "") 'เวลาทำการ
'   colNew.Width = 900
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("งบประมาณค่าจ้างซ่อม", jgexText, , "") 'ค่าจ้างซ่อม
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("งบประมาณค่าอะไหล่", jgexText, , "") 'ค่าอะไหล่
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("วันที่อนุมัติ", jgexText, , "") 'วันที่อนุมัติ
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("หน่วยงานที่ซ่อม", jgexText, , "") 'หน่วยงานที่ซ่อม
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX_Plan_D, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซ่อม", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_SYSTEM_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAJOR_ID", 0, jgexAlignCenter, jgexNoButton, , False)

m_TotalWidth = 5


Call CrateGrid(grdEX_Plan_D, m_GXColumns, m_TotalWidth)

Set mCGridEx_Plan_D = New CGridEX
Set mCArray_Plan_D = New CGrdArray
Call mCArray_Plan_D.init(CONST_COL_COUNT_D)
Call mCGridEx_Plan_D.InitObject(grdEX_Plan_D, mCArray_Plan_D, , False)
mCGridEx_Plan_D.AutoSortColumn = False
mCGridEx_Plan_D.NotColumnResize = False
grdEX_Plan_D.ColumnAutoResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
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

Private Sub SETUI()
On Error GoTo ErrHandle

'   lblOrg_Code.Caption = gUser.ORG_CODE & "-" & gUser.Org_SubCode & " : " & gUser.ORG_NAME
   Call SetOrg_Tag(gUser.ORG_ID, gUser.Org_Center)
'   lblOwnerOrg.Caption = Trim$(lblOrg_Code.Caption)
'   lblOwnerOrg.tag = Trim$(lblOrg_Code.tag)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   
   cmdApprove.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT-NAME"
   cmdPrintDetail.tag = "PRINT-DETAIL"
   
   Call InitForm_Style(Me, True, True)
   
   
   SmartTab.AddMenu "รายละเอียด"
   SmartTab.AddMenu "ข้อมูลการลงนาม"
   SmartTab.ShowMenu
   SmartTab.Selected(0) = True
   
   cboApprReportName.Clone = gCboOfficer
   cboApprReportName.LockLevel = cbsOffice
   
   cboApprAuditName.Clone = gCboOfficer
   cboApprAuditName.LockLevel = cbsOffice
   
   cboApprName.Clone = gCboOfficer
   cboApprName.LockLevel = cbsOffice
   
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(4).Picture = LoadResPicture("CALENDAR", 0)
   
   Call InitGrid1
   Call InitGrid2
   Call bSetUI(initial)
   Call SETUI
   
   If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
   Set mClsPlan_D = New clsPlan
   mLock.UnlockUI
   If Not optW.Enabled Then optW.Enabled = True
   optW.value = True
   optOwnerOrg.value = True
   Call Chk_Enable_Master(ERR_CODE_NO_DATA)
   
   
   Call SetControl(False)
   iMode = initial
   Call SetMode(Me, iMode)
   
   cmdEquip.Enabled = False
   cmdEquip.Left = 60
   
'   Dim Tmp As Long
   mCArray_Plan.Clear
   mCArray_Plan_D.Clear
   mCGridEx_Plan.Rebind
   mCGridEx_Plan_D.Rebind
   txtYear.Text = ""
   txtNum.Text = ""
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

Private Sub SumPrice_Est()
On Error GoTo ErrHandle
Dim i As Long
Dim dblTotal As Double

For i = 1 To mCArray_Plan.ItemCount
   dblTotal = dblTotal + val(Format_Number(Trim$(mCArray_Plan.data(i, CONST_BUDGET_REPAIR)), 2, False)) + val(Format_Number(Trim$(mCArray_Plan.data(i, CONST_BUDGET_PART)), 2, False))
Next

lblTotal.Caption = Format_Number(CStr(dblTotal), 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumPrice_Est")
   err.Raise gErrhandler.LastErrNo, "SumPrice_Est", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control

For Each UI In Controls
   If TypeOf UI Is SmartTextBox Then
      UI.Text = ""
      UI.tag = ""
   ElseIf TypeOf UI Is MaskEdBox Then
      If UI.name = MskAddress.name Then
         UI.Text = gConstOrgAddressFormat
      ElseIf UI.name = "mskDate" Then
         UI.Text = gConstMskDate
      End If
   ElseIf TypeOf UI Is Label Then
'      If UI.name = lblOrg_Code.name Or UI.name = lblYear.name Or UI.name = lblOwnerOrg.name Then
'         UI.Caption = ""
'         UI.tag = ""
'      End If
   ElseIf TypeOf UI Is CommandButton Then
      If UI.name = cmdApprove.name Then
         UI.Enabled = False
      ElseIf UI.name = cmdPrint.name Then
         UI.Visible = False
         UI.Enabled = False
      End If
   End If
Next

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
If Not mCArray_Plan Is Nothing Then Set mCArray_Plan = Nothing
If Not mCGridEx_Plan Is Nothing Then Set mCGridEx_Plan = Nothing
If Not mCArray_Plan_D Is Nothing Then Set mCArray_Plan_D = Nothing
If Not mCGridEx_Plan_D Is Nothing Then Set mCGridEx_Plan_D = Nothing
If Not mLock Is Nothing Then Set mLock = Nothing

Set frmEMSS503 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetOption(ByVal mStatus As String)
On Error GoTo ErrHandle

cmdPrint.Visible = False
cmdPrintDetail.Visible = False

If mStatus = gMajorStatus.MAJOR_STATUS_APP_CODE Then  ' อนุมัติ
   fraX.Visible = False: fraX.Enabled = False
   fraA.Visible = True: fraA.Enabled = True
   txtBudget_Repair.Enabled = True
   txtBudget_Part.Enabled = True
   optOwnerOrg.Enabled = True: optOtherOrg.Enabled = True
   optOwnerOrg.TabStop = True: optOtherOrg.TabStop = True
   cmdFind.Enabled = True
   txtBudget_Repair.Locked = False: txtBudget_Part.Locked = False
   txtBudget_Repair.TabStop = True: txtBudget_Part.TabStop = True
   lblEcoLife.Visible = True
   lblEcoLife.ForeColor = CONST_TEXT_BLUE
   txtEcoLife.Visible = True
   txtEcoLife.Enabled = True
   lblData(3).Visible = True
   cmdEquip.Enabled = True
   
   cmdPrint.Visible = True
   cmdPrintDetail.Visible = True
   
   If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
      fraA.Enabled = False
      fraX.Enabled = False
      cmdEquip.Enabled = False
   End If
   
ElseIf mStatus = gMajorStatus.MAJOR_STATUS_WAIT_CODE Then   'รออนุมัติ
   fraA.Visible = False: fraA.Enabled = False
   fraX.Visible = False: fraX.Enabled = False
   cmdEquip.Enabled = True
   
   If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
      fraA.Enabled = False
      fraX.Enabled = False
      cmdEquip.Enabled = False
   End If
   
ElseIf mStatus = gMajorStatus.MAJOR_STATUS_NO_APP_CODE Then  'ไม่อนุมัติ
   fraA.Visible = True: fraA.Enabled = False
   txtBudget_Repair.Enabled = True
      
   txtBudget_Part.Enabled = True
   cmdFind.Enabled = False
   optOwnerOrg.Enabled = False: optOtherOrg.Enabled = False
   optOwnerOrg.TabStop = False: optOtherOrg.TabStop = False
   txtBudget_Repair.Locked = True: txtBudget_Part.Locked = True
   txtBudget_Repair.TabStop = False: txtBudget_Part.TabStop = False
   fraX.Visible = False: fraX.Enabled = False
   lblEcoLife.Visible = True
   lblEcoLife.ForeColor = CONST_TEXT_BLACK
   txtEcoLife.Visible = True
   txtEcoLife.Enabled = True
   lblData(3).Visible = True
   cmdEquip.Enabled = True
   
   If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
      fraA.Visible = True
      fraA.Enabled = False
      fraX.Enabled = False
      cmdEquip.Enabled = False
   End If
ElseIf mStatus = gMajorStatus.MAJOR_STATUS_CANCEL_CODE Then 'ยกเลิกอนุมัติ

   fraA.Visible = True: fraA.Enabled = False
   txtBudget_Repair.Enabled = True
   txtBudget_Part.Enabled = True
   cmdFind.Enabled = False
   optOwnerOrg.Enabled = False: optOtherOrg.Enabled = False
   optOwnerOrg.TabStop = False: optOtherOrg.TabStop = False
   txtBudget_Repair.Locked = True: txtBudget_Part.Locked = True
   txtBudget_Repair.TabStop = False: txtBudget_Part.TabStop = False
   fraX.Visible = True: fraX.Enabled = True
   lblEcoLife.Visible = True
   lblEcoLife.ForeColor = CONST_TEXT_BLACK
   txtEcoLife.Visible = True
   txtEcoLife.Enabled = True
   lblData(3).Visible = True
   cmdEquip.Enabled = True
   
   If gUser.Org_Center <> gOrgCenter.Org_Center_Y_Code Then
      fraA.Visible = True
      fraX.Visible = True
      fraA.Enabled = False
      fraX.Enabled = False
      cmdEquip.Enabled = False
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOption")
   err.Raise gErrhandler.LastErrNo, "SetOption", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_Plan_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMajor_ID As String
Dim errCode As Long

If grdEX_Plan.ItemCount = 1 Then
      Call FillData
      Call EnableFrame
      If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
         cmdEquip.Enabled = True
      Else
         cmdEquip.Enabled = False
      End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Plan_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_Plan_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMajor_ID As String
Dim errCode As Long

If grdEX_Plan.ItemCount > 1 Then
   Call FillData
   Call EnableFrame
      If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
         cmdEquip.Enabled = True
      Else
         cmdEquip.Enabled = False
      End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Plan_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_Change()
On Error GoTo ErrHandle

txtOtherName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "หน่วยงาน") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optA_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearDetail
'If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
   Call SetOption(gMajorStatus.MAJOR_STATUS_APP_CODE)
'End If
'   fraX.Visible = False
'   fraA.Visible = True: fraA.Enabled = True: optOwnerOrg.Enabled = True: optOtherOrg.Enabled = True: cmdFind(0).Enabled = True: txtEst_Repair.Locked = False: txtEst_Part.Locked = False
'   fraDate.Visible = True
'   lblDate.Caption = "วันที่อนุมัติ / ไม่อนุมัติ"

   If BudgetYear <> "" And PlanApprID <> "" Then
      If Not GetPlanRepairAppr Then GoTo BEFORE_EXIT
   End If
   
If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
   Call FillData
Else
   Call FillData
   fraUIT1.Enabled = True
   cmdApprove.Enabled = False
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optA_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearDetail
'If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
   Call SetOption(gMajorStatus.MAJOR_STATUS_NO_APP_CODE)
'End If
'   fraA.Visible = True: fraA.Enabled = False: optOwnerOrg.Enabled = False: optOtherOrg.Enabled = False: cmdFind(0).Enabled = False: txtEst_Repair.Locked = True: txtEst_Part.Locked = True
'   fraX.Visible = False
'   fraDate.Visible = True
'   lblDate.Caption = "วันที่อนุมัติ / ไม่อนุมัติ"

lblEcoLife.Visible = True
txtEcoLife.Visible = True
txtEcoLife.Enabled = False
lblData(3).Visible = True
txtBudget_Repair.Enabled = False
txtBudget_Part.Enabled = False
Label17.ForeColor = &H0&
Label19.ForeColor = &H0&
If BudgetYear <> "" And PlanApprID <> "" Then
   If Not GetPlanRepairAppr Then GoTo BEFORE_EXIT
End If

If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
   Call FillData
Else
   Call FillData
   cmdApprove.Enabled = False
   fraUIT1.Enabled = True
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optOtherOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   MskAddress.Enabled = True
   cmdFind.Enabled = True
   If MskAddress = gConstOrgAddressFormat Then
      MskAddress.tag = gUser.ORG_ID
      MskAddress.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
      txtOtherName.Text = gUser.ORG_NAME
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optOtherOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optOwnerOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
'   lblOwnerOrg.Caption = Trim$(lblOrg_Code.Caption)
'   lblOwnerOrg.tag = Trim$(lblOrg_Code.tag)
   MskAddress.Text = gConstOrgAddressFormat
   txtOtherName.Text = ""
   MskAddress.Enabled = False
   cmdFind.Enabled = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optOwnerOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optW_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearDetail
'If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
   Call SetOption(gMajorStatus.MAJOR_STATUS_WAIT_CODE)
'End If

   fraA.Visible = False
   fraX.Visible = False
   
If BudgetYear <> "" And PlanApprID <> "" Then
   If Not GetPlanRepairAppr Then GoTo BEFORE_EXIT
End If

If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
   Call FillData
Else
   Call FillData
   fraUIT1.Enabled = True
   cmdApprove.Enabled = False
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optW_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearDetail()
   mskDate(1).Text = gConstMskDate
   txtEcoLife.Text = ""
   txtBudget_Repair.Text = ""
   txtBudget_Part.Text = ""
   optOwnerOrg.value = False
   optOtherOrg.value = False
   lblOwnerOrg.Caption = ""
   MskAddress.Text = gConstOrgAddressFormat
   txtOtherName.Text = ""
   txtRemark_Cancel.Text = ""
   txtMachine.Text = ""
   txtMachineName.Text = ""
   txtEst_Repair.Text = ""
   txtEst_Part.Text = ""
   
   cboApprReportName.Text = ""
   txtApprReportPos.Text = ""
   mskDate(2).Text = gConstMskDate
   
   cboApprAuditName.Text = ""
   txtApprAuditPos.Text = ""
   mskDate(3).Text = gConstMskDate
   
   cboApprName.Text = ""
   txtApprPos.Text = ""
   mskDate(4).Text = gConstMskDate
End Sub

Private Sub optX_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearDetail
'If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
   Call SetOption(gMajorStatus.MAJOR_STATUS_CANCEL_CODE)
'End If
'   fraA.Visible = True: fraA.Enabled = False: optOwnerOrg.Enabled = False: optOtherOrg.Enabled = False: cmdFind(0).Enabled = False: txtEst_Repair.Locked = True: txtEst_Part.Locked = True
'   fraX.Visible = True
'   fraDate.Visible = True
'   lblDate.Caption = "วันที่ยกเลิกอนุมัติ"
fraA.Enabled = False
txtBudget_Repair.Enabled = False
txtBudget_Part.Enabled = False
txtEcoLife.Enabled = False

lblEcoLife.ForeColor = &H0&
Label17.ForeColor = &H0&
Label19.ForeColor = &H0&

If BudgetYear <> "" And PlanApprID <> "" Then
   If Not GetPlanRepairAppr Then GoTo BEFORE_EXIT
End If

If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then
   Call FillData
Else
   Call FillData
   cmdApprove.Enabled = False
   fraUIT1.Enabled = True
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         fraTab(0).Visible = True
         fraTab(1).Visible = False
      Case 1
         fraTab(0).Visible = False
         fraTab(1).Visible = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudget_Part_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtBudget_Part, 2, False)
Call SetHighLightTextBox(txtBudget_Part)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudget_Part_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudget_Part_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtBudget_Part, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudget_Part_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudget_Repair_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtBudget_Repair, 2, False)
Call SetHighLightTextBox(txtBudget_Repair)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudget_Repair_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudget_Repair_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtBudget_Repair, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudget_Repair_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_Cancel_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtRemark_Cancel)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_Cancel_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub EnableFrame()
On Error GoTo ErrHandle
Dim blnEnable As Boolean

If Trim$(gUser.Org_Center) <> FLAG_Y Then
   blnEnable = False
'   fraUIT1.enabled = blnEnable
   fraA.Enabled = blnEnable
   fraX.Enabled = blnEnable
   cmdApprove.Enabled = blnEnable
Else
   If gUser.Org_Level <> gOrgLevel.Region Or gUser.ORG_TASK <> gOrgTask.Support Then       'R  And S
      blnEnable = False
      fraUIT1.Enabled = blnEnable
      fraA.Enabled = blnEnable
      fraX.Enabled = blnEnable
      cmdApprove.Enabled = blnEnable
   End If
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableFrame")
   err.Raise gErrhandler.LastErrNo, "EnableFrame", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetNameMode(pFlag As Boolean)
On Error GoTo ErrHandle
   
   cmdEdit.Visible = Not pFlag
   cmdEdit.Enabled = Not pFlag And cBoolTag(cmdEdit.tag)
   cmdSave.Visible = pFlag
   cmdSave.Enabled = pFlag
   cmdCancel.Visible = pFlag
   cmdCancel.Enabled = pFlag
   
   cboApprReportName.Enabled = pFlag
   txtApprReportPos.Enabled = pFlag
   mskDate(2).Enabled = pFlag
   cmdDate(2).Enabled = pFlag
   
   cboApprAuditName.Enabled = pFlag
   txtApprAuditPos.Enabled = pFlag
   mskDate(3).Enabled = pFlag
   cmdDate(3).Enabled = pFlag
   
   cboApprName.Enabled = pFlag
   txtApprPos.Enabled = pFlag
   mskDate(4).Enabled = pFlag
   cmdDate(4).Enabled = pFlag
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetNameMode")
   err.Raise gErrhandler.LastErrNo, "SetNameMode", gErrhandler.LastErrMsg
End Sub

Private Sub cboApprReportName_Click()
   txtApprReportPos.Text = cboApprReportName.Text2
End Sub

Private Sub cboApprReportName_Change()
   txtApprReportPos.Text = cboApprReportName.Text2
End Sub

Private Sub cboApprAuditName_Click()
   txtApprAuditPos.Text = cboApprAuditName.Text2
End Sub

Private Sub cboApprAuditName_Change()
   txtApprAuditPos.Text = cboApprAuditName.Text2
End Sub

Private Sub cboApprName_Click()
   txtApprPos.Text = cboApprName.Text2
End Sub

Private Sub cboApprName_Change()
   txtApprPos.Text = cboApprName.Text2
End Sub
