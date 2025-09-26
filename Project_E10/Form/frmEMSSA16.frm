VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSA16 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8055
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   12855
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8055
   ScaleWidth      =   12855
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10080
      TabIndex        =   23
      Top             =   6660
      Width           =   1335
   End
   Begin EMS.SmartTextBox txtF140Addr 
      Height          =   315
      Left            =   510
      TabIndex        =   109
      Top             =   7620
      Visible         =   0   'False
      Width           =   7905
      _ExtentX        =   13944
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ข้อมูลการปรับ"
      Height          =   6630
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraHead 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   1785
         Left            =   360
         TabIndex        =   2
         Top             =   240
         Width           =   11295
         Begin VB.OptionButton optSupplierTypeS 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ท่าน/ห้าง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   8400
            TabIndex        =   4
            Top             =   1110
            Width           =   1215
         End
         Begin VB.OptionButton optSupplierTypeC 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บริษัท"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   9840
            TabIndex        =   3
            Top             =   1110
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtF1281No 
            Height          =   315
            Left            =   2040
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   30
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtF128No 
            Height          =   315
            Left            =   2040
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   390
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtF101No 
            Height          =   315
            Left            =   2040
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   750
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtF101Date 
            Height          =   315
            Left            =   5040
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   750
            Width           =   1215
            _ExtentX        =   2143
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
         Begin EMS.SmartTextBox txtF128Date 
            Height          =   315
            Left            =   5040
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   390
            Width           =   1215
            _ExtentX        =   2143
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
         Begin EMS.SmartTextBox txtF1281Date 
            Height          =   315
            Left            =   5040
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   30
            Width           =   1215
            _ExtentX        =   2143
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
         Begin EMS.SmartTextBox txtExpireDate 
            Height          =   315
            Left            =   2040
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1110
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtSupplierName 
            Height          =   315
            Left            =   5040
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   1110
            Width           =   3015
            _ExtentX        =   5318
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
         Begin EMS.SmartTextBox txtFineRemark 
            Height          =   315
            Left            =   2025
            TabIndex        =   107
            TabStop         =   0   'False
            Top             =   1470
            Width           =   9075
            _ExtentX        =   16007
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   1245
            TabIndex        =   108
            Top             =   1500
            Width           =   675
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบตรวจรับเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   20
            Top             =   60
            Width           =   1125
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบสั่งซื้อ/ใบสั่งจ้างเลขที่"
            Height          =   195
            Left            =   345
            TabIndex        =   19
            Top             =   420
            Width           =   1590
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4455
            TabIndex        =   18
            Top             =   60
            Width           =   480
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   4455
            TabIndex        =   17
            Top             =   420
            Width           =   480
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบขอซื้อ/จ้างเลขที่"
            Height          =   195
            Left            =   690
            TabIndex        =   16
            Top             =   780
            Width           =   1245
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันสิ้นสุดการส่งมอบ"
            Height          =   195
            Left            =   585
            TabIndex        =   15
            Top             =   1140
            Width           =   1350
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   4455
            TabIndex        =   14
            Top             =   780
            Width           =   480
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ขาย/ผู้รับจ้าง"
            Height          =   195
            Left            =   3945
            TabIndex        =   13
            Top             =   1140
            Width           =   990
         End
      End
      Begin VB.Frame fraF143 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Height          =   3825
         Left            =   120
         TabIndex        =   22
         Top             =   2640
         Width           =   11415
         Begin VB.CommandButton cmdSave 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บันทึก"
            Height          =   375
            Index           =   1
            Left            =   8580
            TabIndex        =   86
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancel 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยกเลิก"
            Height          =   375
            Index           =   1
            Left            =   9960
            TabIndex        =   85
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่ม"
            Height          =   375
            Index           =   1
            Left            =   120
            TabIndex        =   84
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdPrint 
            Caption         =   "พิมพ์"
            Height          =   375
            Index           =   1
            Left            =   4260
            TabIndex        =   83
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdDelete 
            Caption         =   "ลบ"
            Height          =   375
            Index           =   1
            Left            =   2880
            TabIndex        =   82
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไข"
            Height          =   375
            Index           =   1
            Left            =   1500
            TabIndex        =   81
            Top             =   3330
            Width           =   1335
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายละเอียด"
            Height          =   3165
            Left            =   120
            TabIndex        =   24
            Top             =   90
            Width           =   11205
            Begin VB.CommandButton cmdConsignDate 
               Height          =   300
               Left            =   3600
               Style           =   1  'Graphical
               TabIndex        =   27
               TabStop         =   0   'False
               Top             =   1320
               Width           =   315
            End
            Begin VB.CommandButton cmdF143StartDate 
               Height          =   300
               Left            =   3600
               Style           =   1  'Graphical
               TabIndex        =   26
               TabStop         =   0   'False
               Top             =   1680
               Width           =   315
            End
            Begin VB.CommandButton cmdF143EndDate 
               Height          =   300
               Left            =   7110
               Style           =   1  'Graphical
               TabIndex        =   25
               TabStop         =   0   'False
               Top             =   1680
               Width           =   315
            End
            Begin EMS.SmartTextBox txtF143FinePerDay 
               Height          =   315
               Left            =   5940
               TabIndex        =   31
               Top             =   1320
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF143AuthTel 
               Height          =   315
               Left            =   5940
               TabIndex        =   32
               Top             =   2040
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin MSMask.MaskEdBox mskConsignDate 
               Height          =   300
               Left            =   2445
               TabIndex        =   33
               Top             =   1320
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskF143StartDate 
               Height          =   300
               Left            =   2445
               TabIndex        =   34
               Top             =   1680
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskF143EndDate 
               Height          =   300
               Left            =   5940
               TabIndex        =   35
               Top             =   1680
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtF143TotalDay 
               Height          =   315
               Left            =   9210
               TabIndex        =   36
               TabStop         =   0   'False
               Top             =   1320
               Width           =   1185
               _ExtentX        =   2090
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtF143TotalFine 
               Height          =   315
               Left            =   8700
               TabIndex        =   37
               TabStop         =   0   'False
               Top             =   1680
               Width           =   1695
               _ExtentX        =   2990
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtF143Inform 
               Height          =   315
               Left            =   2445
               TabIndex        =   38
               Top             =   960
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF143Subject 
               Height          =   315
               Left            =   2445
               TabIndex        =   39
               Top             =   600
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF143AuthSection 
               Height          =   315
               Left            =   2445
               TabIndex        =   40
               Top             =   2040
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Frame Frame5 
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   0  'None
               Caption         =   "Frame4"
               Enabled         =   0   'False
               Height          =   585
               Left            =   60
               TabIndex        =   98
               Top             =   2490
               Width           =   10965
               Begin EMS.SmartTextBox txtUpdateDate 
                  Height          =   315
                  Index           =   1
                  Left            =   9120
                  TabIndex        =   99
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1800
                  _ExtentX        =   3175
                  _ExtentY        =   556
                  BorderWidth     =   0
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   -2147483630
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
                  Index           =   1
                  Left            =   6060
                  TabIndex        =   100
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1800
                  _ExtentX        =   3175
                  _ExtentY        =   556
                  BorderWidth     =   0
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   -2147483630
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
                  Index           =   1
                  Left            =   3390
                  TabIndex        =   101
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1800
                  _ExtentX        =   3175
                  _ExtentY        =   556
                  BorderWidth     =   0
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   -2147483630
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
                  Index           =   1
                  Left            =   570
                  TabIndex        =   102
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1800
                  _ExtentX        =   3175
                  _ExtentY        =   556
                  BorderWidth     =   0
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   -2147483630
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
               Begin VB.Label lblUpdater 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้ปรับปรุง"
                  Height          =   195
                  Index           =   1
                  Left            =   5340
                  TabIndex        =   106
                  Top             =   180
                  Width           =   675
               End
               Begin VB.Label lblUpdateDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่ปรับปรุง"
                  Height          =   195
                  Index           =   1
                  Left            =   8190
                  TabIndex        =   105
                  Top             =   180
                  Width           =   885
               End
               Begin VB.Label lblCreateDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่สร้าง"
                  Height          =   195
                  Index           =   1
                  Left            =   2670
                  TabIndex        =   104
                  Top             =   180
                  Width           =   645
               End
               Begin VB.Label lblCreater 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้สร้าง"
                  Height          =   195
                  Index           =   1
                  Left            =   30
                  TabIndex        =   103
                  Top             =   180
                  Width           =   435
               End
            End
            Begin VB.CommandButton cmdF143Date 
               Height          =   300
               Left            =   7110
               Style           =   1  'Graphical
               TabIndex        =   28
               TabStop         =   0   'False
               Top             =   240
               Width           =   315
            End
            Begin EMS.SmartTextBox txtF143No 
               Height          =   315
               Left            =   2445
               TabIndex        =   29
               Top             =   240
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin MSMask.MaskEdBox mskF143Date 
               Height          =   300
               Left            =   5940
               TabIndex        =   30
               Top             =   240
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "โทร"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5565
               TabIndex        =   55
               Top             =   2100
               Width           =   270
            End
            Begin VB.Label Label21 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปรับเป็นรายวัน วันละ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4335
               TabIndex        =   53
               Top             =   1380
               Width           =   1500
            End
            Begin VB.Label lblConsignDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ส่งมอบงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1320
               TabIndex        =   50
               Top             =   1380
               Width           =   1050
            End
            Begin VB.Label lblF143StartDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตั้งแต่วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1650
               TabIndex        =   49
               Top             =   1740
               Width           =   720
            End
            Begin VB.Label lblF143EndDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   5340
               TabIndex        =   48
               Top             =   1740
               Width           =   495
            End
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   10485
               TabIndex        =   46
               Top             =   1380
               Width           =   210
            End
            Begin VB.Label Label30 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รวมเป็นเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7785
               TabIndex        =   45
               Top             =   1740
               Width           =   855
            End
            Begin VB.Label Label31 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   10485
               TabIndex        =   44
               Top             =   1740
               Width           =   285
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เรื่อง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2040
               TabIndex        =   43
               Top             =   660
               Width           =   330
            End
            Begin VB.Label Label34 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เรียน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1980
               TabIndex        =   42
               Top             =   1020
               Width           =   390
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8355
               TabIndex        =   54
               Top             =   1380
               Width           =   285
            End
            Begin VB.Label lblF143Date 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   5355
               TabIndex        =   52
               Top             =   300
               Width           =   480
            End
            Begin VB.Label lblF143No 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เอกสารเลขที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1485
               TabIndex        =   51
               Top             =   300
               Width           =   885
            End
            Begin VB.Label Label28 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รวม"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8820
               TabIndex        =   47
               Top             =   1380
               Width           =   285
            End
            Begin VB.Label Label35 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยผู้จัดทำ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1470
               TabIndex        =   41
               Top             =   2100
               Width           =   900
            End
         End
         Begin VB.Shape shpFra2 
            Height          =   4575
            Left            =   0
            Top             =   5000
            Width           =   11655
         End
      End
      Begin VB.Frame fraF140 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Height          =   3825
         Left            =   120
         TabIndex        =   21
         Top             =   2640
         Width           =   11415
         Begin VB.CommandButton cmdSave 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บันทึก"
            Height          =   375
            Index           =   0
            Left            =   8580
            TabIndex        =   88
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancel 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยกเลิก"
            Height          =   375
            Index           =   0
            Left            =   9960
            TabIndex        =   87
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไข"
            Height          =   375
            Index           =   0
            Left            =   1500
            TabIndex        =   80
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdDelete 
            Caption         =   "ลบ"
            Height          =   375
            Index           =   0
            Left            =   2880
            TabIndex        =   79
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdPrint 
            Caption         =   "พิมพ์"
            Height          =   375
            Index           =   0
            Left            =   4260
            TabIndex        =   78
            Top             =   3330
            Width           =   1335
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่ม"
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   77
            Top             =   3330
            Width           =   1335
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายละเอียด"
            Height          =   3165
            Left            =   120
            TabIndex        =   56
            Top             =   90
            Width           =   11205
            Begin EMS.SmartTextBox txtF140ContactNo 
               Height          =   315
               Left            =   2445
               TabIndex        =   60
               Top             =   1320
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF140FinePerDay 
               Height          =   315
               Left            =   5940
               TabIndex        =   61
               Top             =   1320
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF140PayAt 
               Height          =   315
               Left            =   2445
               TabIndex        =   62
               Top             =   1680
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF140AuthTel 
               Height          =   315
               Left            =   5940
               TabIndex        =   63
               Top             =   2040
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF140Subject 
               Height          =   315
               Left            =   2445
               TabIndex        =   64
               Top             =   600
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF140Inform 
               Height          =   315
               Left            =   2445
               TabIndex        =   65
               Top             =   960
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtF140AuthSection 
               Height          =   315
               Left            =   2445
               TabIndex        =   66
               Top             =   2040
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Frame Frame4 
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   0  'None
               Caption         =   "Frame4"
               Enabled         =   0   'False
               Height          =   585
               Left            =   60
               TabIndex        =   89
               Top             =   2490
               Width           =   10965
               Begin EMS.SmartTextBox txtUpdateDate 
                  Height          =   315
                  Index           =   0
                  Left            =   9120
                  TabIndex        =   90
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1800
                  _ExtentX        =   3175
                  _ExtentY        =   556
                  BorderWidth     =   0
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   -2147483630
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
                  Index           =   0
                  Left            =   6060
                  TabIndex        =   91
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1800
                  _ExtentX        =   3175
                  _ExtentY        =   556
                  BorderWidth     =   0
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   -2147483630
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
                  Index           =   0
                  Left            =   3390
                  TabIndex        =   92
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1800
                  _ExtentX        =   3175
                  _ExtentY        =   556
                  BorderWidth     =   0
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   -2147483630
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
                  Index           =   0
                  Left            =   570
                  TabIndex        =   93
                  TabStop         =   0   'False
                  Top             =   180
                  Width           =   1800
                  _ExtentX        =   3175
                  _ExtentY        =   556
                  BorderWidth     =   0
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  ForeColor       =   -2147483630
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
               Begin VB.Label lblCreater 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้สร้าง"
                  Height          =   195
                  Index           =   0
                  Left            =   30
                  TabIndex        =   97
                  Top             =   180
                  Width           =   435
               End
               Begin VB.Label lblCreateDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่สร้าง"
                  Height          =   195
                  Index           =   0
                  Left            =   2670
                  TabIndex        =   96
                  Top             =   180
                  Width           =   645
               End
               Begin VB.Label lblUpdateDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่ปรับปรุง"
                  Height          =   195
                  Index           =   0
                  Left            =   8190
                  TabIndex        =   95
                  Top             =   180
                  Width           =   885
               End
               Begin VB.Label lblUpdater 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้ปรับปรุง"
                  Height          =   195
                  Index           =   0
                  Left            =   5340
                  TabIndex        =   94
                  Top             =   180
                  Width           =   675
               End
            End
            Begin VB.CommandButton cmdF140Date 
               Height          =   300
               Left            =   7125
               Style           =   1  'Graphical
               TabIndex        =   57
               TabStop         =   0   'False
               Top             =   240
               Width           =   315
            End
            Begin EMS.SmartTextBox txtF140No 
               Height          =   315
               Left            =   2445
               TabIndex        =   58
               Top             =   240
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin MSMask.MaskEdBox mskF140Date 
               Height          =   300
               Left            =   5940
               TabIndex        =   59
               Top             =   240
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปรับตามข้อกำหนดในสัญญาข้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   270
               TabIndex        =   74
               Top             =   1380
               Width           =   2100
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปรับวันละ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5160
               TabIndex        =   73
               Top             =   1380
               Width           =   675
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8355
               TabIndex        =   72
               Top             =   1380
               Width           =   285
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ชำระ ณ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1845
               TabIndex        =   71
               Top             =   1740
               Width           =   525
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "โทร"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5565
               TabIndex        =   70
               Top             =   2100
               Width           =   270
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เรื่อง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2040
               TabIndex        =   69
               Top             =   660
               Width           =   330
            End
            Begin VB.Label Label33 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เรียน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1980
               TabIndex        =   68
               Top             =   1020
               Width           =   390
            End
            Begin VB.Label Label23 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยผู้จัดทำ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1500
               TabIndex        =   67
               Top             =   2100
               Width           =   900
            End
            Begin VB.Label lblF140No 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เอกสารเลขที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1485
               TabIndex        =   76
               Top             =   300
               Width           =   885
            End
            Begin VB.Label lblF140Date 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   5355
               TabIndex        =   75
               Top             =   300
               Width           =   480
            End
         End
         Begin VB.Shape shpFra4 
            Height          =   4575
            Left            =   0
            Top             =   5000
            Width           =   11655
         End
      End
      Begin EMS_Control.SmartTab tbMainTab 
         Height          =   405
         Left            =   120
         TabIndex        =   1
         Top             =   2280
         Width           =   10005
         _ExtentX        =   20188
         _ExtentY        =   714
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
   End
   Begin EMS.SmartTextBox txtF143Addr 
      Height          =   315
      Left            =   510
      TabIndex        =   111
      Top             =   7230
      Visible         =   0   'False
      Width           =   7905
      _ExtentX        =   13944
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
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
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ที่อยู่"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   180
      TabIndex        =   112
      Top             =   7290
      Visible         =   0   'False
      Width           =   300
   End
   Begin VB.Label lblF140Addr 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ที่อยู่"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   180
      TabIndex        =   110
      Top             =   7680
      Visible         =   0   'False
      Width           =   300
   End
End
Attribute VB_Name = "frmEMSSA16"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSSA16"
Private Const TITLE_NAME As String = "ข้อมูลการปรับ"
Private Const SCREEN_ID As String = "EMSSA16"

Public Event UnloadForm()

Private Const CONST_F140_FRAME As Integer = 0
Private Const CONST_F143_FRAME As Integer = 1

Private mParentForm As Form
Private mDebitStatus As Boolean

Private iModeF140 As Enum_ScrMode
Private iModeF143 As Enum_ScrMode

Private mF128ID As String
Private mOrgID As String
Private mSupplierID As String
Private mF140ID As String
Private mF143ID As String
Private mSupplierType As String
Private mFineRemark As String

'------------------------------------------ Function --------------------------------------------

Public Property Let SetParentForm(pForm As Form)
   Set mParentForm = pForm
End Property

Public Sub InitSA19(pF128_ID As String, pORG_ID As String _
                  , pSUPPLIER_ID As String, pF140_ID As String, pF143_ID As String _
                  , pF1281_NO As String, pF1281_DATE As String, pF101_NO As String _
                  , pF101_DATE As String, pF128_NO As String, pF128_DATE As String _
                  , pEXPIRE_DATE As String, pSUPPLIER_NAME As String, pDebitStatus As Boolean)
On Error GoTo ErrHandle

   mF128ID = pF128_ID
   mDebitStatus = Not pDebitStatus
   
   Call ClearF140
   Call ClearF143
   
   If Not GetF140(False) Then
      iModeF140 = Initial
   Else
      iModeF140 = Ready
   End If

   If Not GetF143(False) Then
      iModeF143 = Initial
   Else
      iModeF143 = Ready
   End If
   
   If Not iModeF140 = Ready And Not iModeF143 = Ready Then
      mOrgID = pORG_ID
      mSupplierID = pSUPPLIER_ID
      mF140ID = pF140_ID
      mF143ID = pF143_ID
   
      txtF1281No.Text = pF1281_NO
      txtF1281Date.Text = pF1281_DATE
   
      txtF101No.Text = pF101_NO
      txtF101Date.Text = pF101_DATE
   
      txtF128No.Text = pF128_NO
      txtF128Date.Text = pF128_DATE
   
      txtExpireDate.Text = pEXPIRE_DATE
      txtSupplierName.Text = pSUPPLIER_NAME
   End If
   
   Call SetMode_EX(iModeF140, CONST_F140_FRAME)
   Call SetMode_EX(iModeF143, CONST_F143_FRAME)
      
   Call SetLocalMode(iModeF140, CONST_F140_FRAME)
   Call SetLocalMode(iModeF143, CONST_F143_FRAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitSA19")
   Err.Raise gErrhandler.LastErrNo, "InitSA19", gErrhandler.LastErrMsg
End Sub

Private Sub RefreshFineAmount()
On Error GoTo ErrHandle
Dim dateStartDate As Date
Dim dateEndDate As Date

Dim lngFineDay As Long

Dim dblFinePerDay As Double
Dim dblFineAmount As Double

   If mskF143StartDate.Text = gConstMskDate Or mskF143EndDate.Text = gConstMskDate Then
      txtF143TotalFine.Text = ""
      txtF143TotalDay.Text = ""
   
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskF143StartDate.Text, False, dateStartDate, lblF143StartDate.Caption, False, False) Or _
      Not Validate_Date(mskF143EndDate.Text, False, dateEndDate, lblF143EndDate.Caption, False, False) Then
      
      txtF143TotalDay.Text = ""
      txtF143TotalFine.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   lngFineDay = dateEndDate - dateStartDate
   If lngFineDay >= 0 Then
      lngFineDay = lngFineDay + 1
   End If
   
   If Len(txtF143FinePerDay.Text) > 0 Then
      dblFinePerDay = CDbl(UnFormat_Number(txtF143FinePerDay.Text))
      dblFineAmount = dblFinePerDay * lngFineDay
      
      txtF143TotalFine.Text = Format_Number(dblFineAmount)
   Else
      txtF143TotalFine.Text = ""
   End If
   
   txtF143TotalDay.Text = CStr(lngFineDay)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshFineAmount")
   Err.Raise gErrhandler.LastErrNo, "RefreshFineAmount", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   tbMainTab.AddMenu ("แบบแจ้งการปรับตามสัญญาซื้อขาย/ใบสั่งซื้อ")
   tbMainTab.AddMenu ("แบบการแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง")
   tbMainTab.ShowMenu
   tbMainTab.Selected(0) = True
      
   Call SetSmartTextBoxProperty(txtFineRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(optSupplierTypeS, i)
   Call SetCtrlProperty(optSupplierTypeC, i)
   
   Call SetCtrlProperty(tbMainTab, i)
   
   'Tab F140
   Call SetSmartTextBoxProperty(txtF140No, i, , , gMaxLengthDocNo)
   Call SetCtrlProperty(mskF140Date, i)
   Call SetCtrlProperty(cmdF140Date, i)
   
   Call SetSmartTextBoxProperty(txtF140Addr, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtF140Subject, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtF140Inform, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtF140ContactNo, i, , , gMaxLengthDocNo)
   Call SetSmartTextBoxProperty(txtF140FinePerDay, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtF140PayAt, i, , , gMaxLengthName)
   
   Call SetSmartTextBoxProperty(txtF140AuthSection, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtF140AuthTel, i, , , gMaxLengthName)
   
   Call SetCtrlProperty(cmdAdd(0), i)
   Call SetCtrlProperty(cmdEdit(0), i)
   Call SetCtrlProperty(cmdDelete(0), i)
   Call SetCtrlProperty(cmdPrint(0), i)
   
   Call SetCtrlProperty(cmdSave(0), i)
   Call SetCtrlProperty(cmdCancel(0), i)
   
   'Tab F143
   Call SetSmartTextBoxProperty(txtF143No, i, , , gMaxLengthDocNo)
   Call SetCtrlProperty(mskF143Date, i)
   Call SetCtrlProperty(cmdF143Date, i)
   
   Call SetSmartTextBoxProperty(txtF143Addr, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtF143Subject, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtF143Inform, i, , , gMaxLengthName)
   
   Call SetCtrlProperty(mskConsignDate, i)
   Call SetCtrlProperty(cmdConsignDate, i)
   Call SetSmartTextBoxProperty(txtF143FinePerDay, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtF143TotalDay, i, True, eNumberOnly, , Align_Center)
   Call SetCtrlProperty(mskF143StartDate, i)
   Call SetCtrlProperty(cmdF143StartDate, i)
   
   Call SetCtrlProperty(mskF143EndDate, i)
   Call SetCtrlProperty(cmdF143EndDate, i)
   
   Call SetSmartTextBoxProperty(txtF143TotalFine, i, True)
   
   Call SetSmartTextBoxProperty(txtF143AuthSection, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtF143AuthTel, i, , , gMaxLengthName)
   
   Call SetCtrlProperty(cmdAdd(1), i)
   Call SetCtrlProperty(cmdEdit(1), i)
   Call SetCtrlProperty(cmdDelete(1), i)
   Call SetCtrlProperty(cmdPrint(1), i)
   
   Call SetCtrlProperty(cmdSave(1), i)
   Call SetCtrlProperty(cmdCancel(1), i)
   
   Call SetCtrlProperty(cmdExit, i)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function ValidateCommonData() As Boolean
On Error GoTo ErrHandle

ValidateCommonData = False

   If optSupplierTypeC.value = False And optSupplierTypeS.value = False Then
      Call GetResMsg(0, "กรุณาเลือกประเภทผู้ขาย", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If optSupplierTypeS.Visible = True And optSupplierTypeS.Enabled = True Then
'         optSupplierTypeS.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateCommonData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCommonData")
   Err.Raise gErrhandler.LastErrNo, "ValidateCommonData", gErrhandler.LastErrMsg
End Function

Private Function ValidateF140Data() As Boolean
On Error GoTo ErrHandle

ValidateF140Data = False

   If Not ValidateCommonData Then GoTo BEFORE_EXIT

   If txtF140No.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblF140No.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF140No.Visible = True And txtF140No.Enabled = True Then
         txtF140No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskF140Date.Text, lblF140Date.Caption, True, True) Then
      mLock.UnlockUI
      If mskF140Date.Visible = True And mskF140Date.Enabled = True Then
         mskF140Date.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateF140Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateF140Data")
   Err.Raise gErrhandler.LastErrNo, "ValidateF140Data", gErrhandler.LastErrMsg
End Function

Private Function ValidateF143Data() As Boolean
On Error GoTo ErrHandle

ValidateF143Data = False

   If Not ValidateCommonData Then GoTo BEFORE_EXIT

   If txtF143No.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblF143No.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF143No.Visible = True And txtF143No.Enabled = True Then
         txtF143No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskF143Date.Text, lblF143Date.Caption, True, True) Then
      mLock.UnlockUI
      If mskF143Date.Visible = True And mskF143Date.Enabled = True Then
         mskF143Date.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskConsignDate.Text, lblConsignDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskConsignDate.Visible = True And mskConsignDate.Enabled = True Then
         mskConsignDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskF143StartDate.Text, lblF143StartDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskF143StartDate.Visible = True And mskF143StartDate.Enabled = True Then
         mskF143StartDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskF143EndDate.Text, lblF143EndDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskF143EndDate.Visible = True And mskF143EndDate.Enabled = True Then
         mskF143EndDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not mskF143EndDate.Text = gConstMskDate Then
      If Not AccValidate_Date_Compare(mskF143EndDate.Text, mskF143StartDate.Text _
                                 , lblF143EndDate.Caption, lblF143StartDate.Caption _
                                 , DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskF143EndDate.Visible = True And mskF143EndDate.Enabled = True Then
            mskF143EndDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

ValidateF143Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateF143Data")
   Err.Raise gErrhandler.LastErrNo, "ValidateF143Data", gErrhandler.LastErrMsg
End Function

Private Sub ClearCommon()
On Error GoTo ErrHandle

   txtF1281No.Text = ""
   txtF1281Date.Text = ""
   
   txtF101No.Text = ""
   txtF101Date.Text = ""
   
   txtF128No.Text = ""
   txtF128Date.Text = ""
   
   txtExpireDate.Text = ""
   txtSupplierName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCommon")
   Err.Raise gErrhandler.LastErrNo, "ClearCommon", gErrhandler.LastErrMsg
End Sub

Private Sub ClearF140(Optional ExceptCommon As Boolean)
On Error GoTo ErrHandle

   If Not ExceptCommon Then
      Call ClearCommon
   End If
   
   mF140ID = ""

   txtF140No.Text = ""

   mskF140Date.Text = gConstMskDate

   txtF140Addr.Text = ""
   txtF140Subject.Text = ""
   txtF140Inform.Text = ""
   
   txtF140ContactNo.Text = ""
   txtF140FinePerDay.Text = ""
   txtF140PayAt.Text = ""
   txtF140AuthSection.Text = ""
   txtF140AuthTel.Text = ""
   
   txtCreateUser(CONST_F140_FRAME).Text = ""
   txtCreateDate(CONST_F140_FRAME).Text = ""
   txtUpdateUser(CONST_F140_FRAME).Text = ""
   txtUpdateDate(CONST_F140_FRAME).Text = ""
   
   If mF143ID = "" Then
      mFineRemark = ""
      txtFineRemark.Text = ""
      
      mSupplierType = ""
      optSupplierTypeC.value = False
      optSupplierTypeS.value = False
   Else
      txtFineRemark.Text = mFineRemark
      If mSupplierType = "C" Then
         optSupplierTypeC.value = True
         optSupplierTypeS.value = False
      ElseIf mSupplierType = "S" Then
         optSupplierTypeC.value = False
         optSupplierTypeS.value = True
      Else
         optSupplierTypeC.value = False
         optSupplierTypeS.value = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearF140")
   Err.Raise gErrhandler.LastErrNo, "ClearF140", gErrhandler.LastErrMsg
End Sub

Private Sub ClearF143(Optional ExceptCommon As Boolean)
On Error GoTo ErrHandle

   If Not ExceptCommon Then
      Call ClearCommon
   End If
   
   mF143ID = ""

   txtF143No.Text = ""
   mskF143Date.Text = gConstMskDate

   txtF143Addr.Text = ""
   txtF143Subject.Text = ""
   txtF143Inform.Text = ""
   mskConsignDate.Text = gConstMskDate

   txtF143FinePerDay.Text = ""
   
   mskF143StartDate.Text = gConstMskDate
   mskF143EndDate.Text = gConstMskDate
   
   txtF143AuthSection.Text = ""
   txtF143AuthTel.Text = ""
   
   txtCreateUser(CONST_F143_FRAME).Text = ""
   txtCreateDate(CONST_F143_FRAME).Text = ""
   txtUpdateUser(CONST_F143_FRAME).Text = ""
   txtUpdateDate(CONST_F143_FRAME).Text = ""

   If mF140ID = "" Then
      mFineRemark = ""
      txtFineRemark.Text = ""
      
      mSupplierType = ""
      optSupplierTypeC.value = False
      optSupplierTypeS.value = False
   Else
      txtFineRemark.Text = mFineRemark
      If mSupplierType = "C" Then
         optSupplierTypeC.value = True
         optSupplierTypeS.value = False
      ElseIf mSupplierType = "S" Then
         optSupplierTypeC.value = False
         optSupplierTypeS.value = True
      Else
         optSupplierTypeC.value = False
         optSupplierTypeS.value = False
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearF143")
   Err.Raise gErrhandler.LastErrNo, "ClearF143", gErrhandler.LastErrMsg
End Sub

' ----------------------------------------- TRANSACTION & QUERY ------------------------------------

Private Function GetCommonSASDVar(ByVal lngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim TmpDate As String

   mF128ID = SASDGetValue(gSaSc, lngSout, "F128_ID")
   
   txtF1281No.Text = SASDGetValue(gSaSc, lngSout, "F1281_NO")
   txtF1281Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F1281_DATE"))
   
   txtF128No.Text = SASDGetValue(gSaSc, lngSout, "F128_NO")
   txtF128Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F128_DATE"))
   
   txtF101No.Text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   txtF101Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F101_DATE"))
   
   txtExpireDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "EXPIRE_DATE"))
   
   mSupplierID = SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID")
   txtSupplierName.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   mSupplierType = SASDGetValue(gSaSc, lngSout, "SUPPLIER_TYPE")
   mFineRemark = SASDGetValue(gSaSc, lngSout, "FINE_REMARK")
   txtFineRemark.Text = mFineRemark

   If mSupplierType = "C" Then
      optSupplierTypeC.value = True
      optSupplierTypeS.value = False
   ElseIf mSupplierType = "S" Then
      optSupplierTypeC.value = False
      optSupplierTypeS.value = True
   Else
      optSupplierTypeC.value = False
      optSupplierTypeS.value = False
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCommonSASDVar")
   Err.Raise gErrhandler.LastErrNo, "GetCommonSASDVar", gErrhandler.LastErrMsg
End Function

Private Function AddCommonSASDVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sSupplierType As String
Dim sFineRemark As String

AddCommonSASDVar = False

   If optSupplierTypeC.value = True Then
      sSupplierType = "C"
   ElseIf optSupplierTypeS.value = True Then
      sSupplierType = "S"
   End If
   
   sFineRemark = Trim$(txtFineRemark.Text)

   If Not SASDAddVar(gSaSc, pSASD, "FINE_REMARK", sFineRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_TYPE", sSupplierType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_ID", mF128ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT

AddCommonSASDVar = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCommonSASDVar")
   Err.Raise gErrhandler.LastErrNo, "AddCommonSASDVar", gErrhandler.LastErrMsg
End Function

' F140 -------------------------------------------------------------------------------

Private Function InsertF140() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim sF140No As String
Dim sF140Date As String
Dim sAddr As String
Dim sSubject As String
Dim sInform As String
Dim sContractNo As String
Dim sFinePerDay As String
Dim sPayAt As String
Dim sAuthSection As String
Dim sAuthTel As String

InsertF140 = False

   sServiceName = "E10_InsF140"
   
   sF140No = Trim$(txtF140No.Text)
   sF140Date = DateDMY2YMD(mskF140Date.Text)
   sAddr = Trim$(txtF140Addr.Text)
   sSubject = Trim$(txtF140Subject.Text)
   sInform = Trim$(txtF140Inform.Text)
   sContractNo = Trim$(txtF140ContactNo.Text)
   sFinePerDay = IIf(txtF140FinePerDay.Text = "", "", UnFormat_Number(txtF140FinePerDay.Text))
   sPayAt = Trim$(txtF140PayAt.Text)
   sAuthSection = Trim$(txtF140AuthSection.Text)
   sAuthTel = Trim$(txtF140AuthTel.Text)

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not AddCommonSASDVar(lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", mF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F140_NO", sF140No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F140_DATE", sF140Date) Then GoTo BEFORE_EXIT
   
   If Not sAddr = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "ADDR", sAddr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sSubject = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SUBJECT", sSubject) Then GoTo BEFORE_EXIT
   End If
   
   If Not sInform = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "INFORM", sInform) Then GoTo BEFORE_EXIT
   End If
   
   If Not sContractNo = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "CONTRACT_NO", sContractNo) Then GoTo BEFORE_EXIT
   End If
   
   If Not sFinePerDay = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_PERDAY", sFinePerDay) Then GoTo BEFORE_EXIT
   End If
   
   If Not sPayAt = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "PAY_AT", sPayAt) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAuthSection = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "AUTH_SECTION", sAuthSection) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAuthTel = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "AUTH_TEL", sAuthTel) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   
   mF140ID = SASDGetValue(gSaSc, lngSout, "F140_ID")
   
InsertF140 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "InsertF140")
   Err.Raise gErrhandler.LastErrNo, "InsertF140", gErrhandler.LastErrMsg
End Function

Private Function UpdateF140() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim sSupplierType As String
Dim sF140No As String
Dim sF140Date As String
Dim sAddr As String
Dim sSubject As String
Dim sInform As String
Dim sContractNo As String
Dim sFinePerDay As String
Dim sPayAt As String
Dim sAuthSection As String
Dim sAuthTel As String

UpdateF140 = False

   sServiceName = "E10_UpdF140"

   sF140No = Trim$(txtF140No.Text)
   sF140Date = DateDMY2YMD(mskF140Date.Text)
   sAddr = Trim$(txtF140Addr.Text)
   sSubject = Trim$(txtF140Subject.Text)
   sInform = Trim$(txtF140Inform.Text)
   sContractNo = Trim$(txtF140ContactNo.Text)
   sFinePerDay = IIf(txtF140FinePerDay.Text = "", "", UnFormat_Number(txtF140FinePerDay.Text))
   sPayAt = Trim$(txtF140PayAt.Text)
   sAuthSection = Trim$(txtF140AuthSection.Text)
   sAuthTel = Trim$(txtF140AuthTel.Text)

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not AddCommonSASDVar(lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F140_ID", mF140ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F140_NO", sF140No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F140_DATE", sF140Date) Then GoTo BEFORE_EXIT
   
   If Not sAddr = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "ADDR", sAddr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sSubject = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SUBJECT", sSubject) Then GoTo BEFORE_EXIT
   End If
   
   If Not sInform = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "INFORM", sInform) Then GoTo BEFORE_EXIT
   End If
   
   If Not sContractNo = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "CONTRACT_NO", sContractNo) Then GoTo BEFORE_EXIT
   End If
   
   If Not sFinePerDay = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_PERDAY", sFinePerDay) Then GoTo BEFORE_EXIT
   End If
   
   If Not sPayAt = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "PAY_AT", sPayAt) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAuthSection = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "AUTH_SECTION", sAuthSection) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAuthTel = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "AUTH_TEL", sAuthTel) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

UpdateF140 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF140")
   Err.Raise gErrhandler.LastErrNo, "UpdateF140", gErrhandler.LastErrMsg
End Function

Private Function DeleteF140() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

DeleteF140 = False

   sServiceName = "E10_DelF140"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", mF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F140_ID", mF140ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

DeleteF140 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF140")
   Err.Raise gErrhandler.LastErrNo, "DeleteF140", gErrhandler.LastErrMsg
End Function

Private Function GetF140(Optional pShowMsg As Boolean) As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim sTempDate As String

GetF140 = False

   sServiceName = "E10_GetF140"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", mF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F140_ID", mF140ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , pShowMsg) Then GoTo BEFORE_EXIT

   Call GetCommonSASDVar(lngSout)

   mF140ID = SASDGetValue(gSaSc, lngSout, "F140_ID")
   
   If mF140ID = "" Then GoTo BEFORE_EXIT
   
   mOrgID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   txtF140No.Text = SASDGetValue(gSaSc, lngSout, "F140_NO")
   
   sTempDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "F140_DATE"))
   mskF140Date.Text = IIf(sTempDate = "", gConstMskDate, sTempDate)
   
   txtF140Addr.Text = SASDGetValue(gSaSc, lngSout, "ADDR")
   txtF140Subject.Text = SASDGetValue(gSaSc, lngSout, "SUBJECT")
   txtF140Inform.Text = SASDGetValue(gSaSc, lngSout, "INFORM")
   txtF140ContactNo.Text = SASDGetValue(gSaSc, lngSout, "CONTRACT_NO")
   txtF140FinePerDay.Text = SASDGetValue(gSaSc, lngSout, "FINE_PERDAY")
   txtF140PayAt.Text = SASDGetValue(gSaSc, lngSout, "PAY_AT")
   txtF140AuthSection.Text = SASDGetValue(gSaSc, lngSout, "AUTH_SECTION")
   txtF140AuthTel.Text = SASDGetValue(gSaSc, lngSout, "AUTH_TEL")
   
   txtCreateUser(CONST_F140_FRAME).Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate(CONST_F140_FRAME).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser(CONST_F140_FRAME).Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate(CONST_F140_FRAME).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))

GetF140 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "GetF140")
   Err.Raise gErrhandler.LastErrNo, "GetF140", gErrhandler.LastErrMsg
End Function

' F143 -------------------------------------------------------------------------------

Private Function InsertF143() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim sF143No As String
Dim sF143Date As String
Dim sAddr As String
Dim sSubject As String
Dim sInform As String
Dim sConsignDate As String
Dim sFineAmount As String
Dim sFinePerDay As String
Dim sFineStartDate As String
Dim sFineEndDate As String
Dim sFineDay As String
Dim sAuthSection As String
Dim sAuthTel As String

InsertF143 = False

   sServiceName = "E10_InsF143"
   
   sF143No = Trim$(txtF143No.Text)
   sF143Date = DateDMY2YMD(mskF143Date.Text)
   sAddr = Trim$(txtF143Addr.Text)
   sSubject = Trim$(txtF143Subject.Text)
   sInform = Trim$(txtF143Inform.Text)
   sConsignDate = DateDMY2YMD(mskConsignDate.Text)
   sFinePerDay = IIf(txtF143FinePerDay.Text = "", "", UnFormat_Number(txtF143FinePerDay.Text))
   sFineStartDate = DateDMY2YMD(mskF143StartDate.Text)
   sFineEndDate = DateDMY2YMD(mskF143EndDate.Text)
   sFineDay = Trim$(txtF143TotalDay.Text)
   sAuthSection = Trim$(txtF143AuthSection.Text)
   sAuthTel = Trim$(txtF143AuthTel.Text)
   
   sFineAmount = IIf(txtF143TotalFine.Text = "", "", UnFormat_Number(txtF143TotalFine.Text))

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not AddCommonSASDVar(lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F143_NO", sF143No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F143_DATE", sF143Date) Then GoTo BEFORE_EXIT
   
   If Not sSubject = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SUBJECT", sSubject) Then GoTo BEFORE_EXIT
   End If
   
   If Not sInform = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "INFORM", sInform) Then GoTo BEFORE_EXIT
   End If
   
   If Not sConsignDate = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "CONSIGN_DATE", sConsignDate) Then GoTo BEFORE_EXIT
   End If

   If Not sFinePerDay = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_PERDAY", sFinePerDay) Then GoTo BEFORE_EXIT
   End If

   
   If Not sFineStartDate = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_START_DATE", sFineStartDate) Then GoTo BEFORE_EXIT
   End If
   
   If Not sFineEndDate = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_END_DATE", sFineEndDate) Then GoTo BEFORE_EXIT
   End If
   
   If Not sFineDay = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_DAY", sFineDay) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAuthSection = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "AUTH_SECTION", sAuthSection) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAuthTel = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "AUTH_TEL", sAuthTel) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mF143ID = SASDGetValue(gSaSc, lngSout, "F143_ID")

InsertF143 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "InsertF143")
   Err.Raise gErrhandler.LastErrNo, "InsertF143", gErrhandler.LastErrMsg
End Function

Private Function UpdateF143() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim sF143No As String
Dim sF143Date As String
Dim sAddr As String
Dim sSubject As String
Dim sInform As String
Dim sConsignDate As String
Dim sFinePerDay As String
Dim sFineStartDate As String
Dim sFineEndDate As String
Dim sFineDay As String
Dim sAuthSection As String
Dim sAuthTel As String

UpdateF143 = False

   sServiceName = "E10_UpdF143"

   sF143No = Trim$(txtF143No.Text)
   sF143Date = DateDMY2YMD(mskF143Date.Text)
   sAddr = Trim$(txtF143Addr.Text)
   sSubject = Trim$(txtF143Subject.Text)
   sInform = Trim$(txtF143Inform.Text)
   sConsignDate = DateDMY2YMD(mskConsignDate.Text)
   sFinePerDay = IIf(txtF143FinePerDay.Text = "", "", UnFormat_Number(txtF143FinePerDay.Text))
   sFineStartDate = DateDMY2YMD(mskF143StartDate.Text)
   sFineEndDate = DateDMY2YMD(mskF143EndDate.Text)
   sFineDay = Trim$(txtF143TotalDay.Text)
   sAuthSection = Trim$(txtF143AuthSection.Text)
   sAuthTel = Trim$(txtF143AuthTel.Text)

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not AddCommonSASDVar(lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F143_ID", mF143ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "F143_NO", sF143No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F143_DATE", sF143Date) Then GoTo BEFORE_EXIT
   
   If Not sAddr = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "ADDR", sAddr) Then GoTo BEFORE_EXIT
   End If
   
   If Not sSubject = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SUBJECT", sSubject) Then GoTo BEFORE_EXIT
   End If
   
   If Not sInform = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "INFORM", sInform) Then GoTo BEFORE_EXIT
   End If
   
   If Not sConsignDate = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "CONSIGN_DATE", sConsignDate) Then GoTo BEFORE_EXIT
   End If
   
   If Not sFinePerDay = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_PERDAY", sFinePerDay) Then GoTo BEFORE_EXIT
   End If

   If Not sFineStartDate = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_START_DATE", sFineStartDate) Then GoTo BEFORE_EXIT
   End If
   
   If Not sFineEndDate = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_END_DATE", sFineEndDate) Then GoTo BEFORE_EXIT
   End If
   
   If Not sFineDay = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FINE_DAY", sFineDay) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAuthSection = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "AUTH_SECTION", sAuthSection) Then GoTo BEFORE_EXIT
   End If
   
   If Not sAuthTel = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "AUTH_TEL", sAuthTel) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

UpdateF143 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF143")
   Err.Raise gErrhandler.LastErrNo, "UpdateF143", gErrhandler.LastErrMsg
End Function

Private Function DeleteF143() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

DeleteF143 = False

   sServiceName = "E10_DelF143"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", mF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F143_ID", mF143ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

DeleteF143 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF143")
   Err.Raise gErrhandler.LastErrNo, "DeleteF143", gErrhandler.LastErrMsg
End Function

Private Function GetF143(Optional pShowMsg As Boolean) As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim sTempDate As String

GetF143 = False

   sServiceName = "E10_GetF143"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", mF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F143_ID", mF143ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , pShowMsg) Then GoTo BEFORE_EXIT

   Call GetCommonSASDVar(lngSout)

   mF143ID = SASDGetValue(gSaSc, lngSout, "F143_ID")
   
   If mF143ID = "" Then GoTo BEFORE_EXIT
   
   mOrgID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   txtF143No.Text = SASDGetValue(gSaSc, lngSout, "F143_NO")
   
   sTempDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "F143_DATE"))
   mskF143Date.Text = IIf(sTempDate = "", gConstMskDate, sTempDate)
   
   txtF143Addr.Text = SASDGetValue(gSaSc, lngSout, "ADDR")
   txtF143Subject.Text = SASDGetValue(gSaSc, lngSout, "SUBJECT")
   txtF143Inform.Text = SASDGetValue(gSaSc, lngSout, "INFORM")
   
   sTempDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "CONSIGN_DATE"))
   mskConsignDate.Text = IIf(sTempDate = "", gConstMskDate, sTempDate)
   
   txtF143FinePerDay.Text = SASDGetValue(gSaSc, lngSout, "FINE_PERDAY")
   
   sTempDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "FINE_START_DATE"))
   mskF143StartDate.Text = IIf(sTempDate = "", gConstMskDate, sTempDate)
   
   sTempDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "FINE_END_DATE"))
   mskF143EndDate.Text = IIf(sTempDate = "", gConstMskDate, sTempDate)
   
   txtF143TotalDay.Text = SASDGetValue(gSaSc, lngSout, "FINE_DAY")
   txtF143AuthSection.Text = SASDGetValue(gSaSc, lngSout, "AUTH_SECTION")
   txtF143AuthTel.Text = SASDGetValue(gSaSc, lngSout, "AUTH_TEL")
   
   txtCreateUser(CONST_F143_FRAME).Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate(CONST_F143_FRAME).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser(CONST_F143_FRAME).Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate(CONST_F143_FRAME).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   Call RefreshFineAmount

GetF143 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSout, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "GetF143")
   Err.Raise gErrhandler.LastErrNo, "GetF143", gErrhandler.LastErrMsg
End Function

' ---------------------------------------- SET MODE ----------------------------------------------

Private Sub SetMode_EX(ScrMode As Enum_ScrMode, Index As Integer)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         cmdAdd(Index).Visible = True
         cmdAdd(Index).Enabled = cBoolTag(cmdAdd(Index).tag) And mDebitStatus
         
         cmdEdit(Index).Visible = False
         cmdEdit(Index).Visible = False
         
         cmdDelete(Index).Visible = False
         cmdDelete(Index).Enabled = False
         
         cmdPrint(Index).Visible = False
         cmdPrint(Index).Enabled = False
         
         cmdSave(Index).Visible = False
         cmdSave(Index).Enabled = False
         
         cmdCancel(Index).Visible = False
         cmdCancel(Index).Enabled = False
         
      Case Ready
         cmdAdd(Index).Visible = True
         cmdAdd(Index).Enabled = False
         
         cmdEdit(Index).Visible = True
         cmdEdit(Index).Enabled = cBoolTag(cmdEdit(Index).tag) And mDebitStatus
         
         cmdDelete(Index).Visible = True
         cmdDelete(Index).Enabled = cBoolTag(cmdDelete(Index).tag) And mDebitStatus
         
         cmdPrint(Index).Visible = True
         cmdPrint(Index).Enabled = cBoolTag(cmdPrint(Index).tag)
         
         cmdSave(Index).Visible = False
         cmdSave(Index).Enabled = False
         
         cmdCancel(Index).Visible = False
         cmdCancel(Index).Enabled = False

      Case Add
         cmdAdd(Index).Visible = True
         cmdAdd(Index).Enabled = False
         
         cmdEdit(Index).Visible = False
         cmdEdit(Index).Enabled = False
         
         cmdDelete(Index).Visible = False
         cmdDelete(Index).Enabled = False
         
         cmdPrint(Index).Visible = False
         cmdPrint(Index).Enabled = False
         
         cmdSave(Index).Visible = True
         cmdSave(Index).Enabled = True
         
         cmdCancel(Index).Visible = True
         cmdCancel(Index).Enabled = True
         
      Case Edit
         cmdAdd(Index).Visible = False
         cmdAdd(Index).Enabled = False
         
         cmdEdit(Index).Visible = True
         cmdEdit(Index).Enabled = False
         
         cmdDelete(Index).Visible = False
         cmdDelete(Index).Enabled = False
         
         cmdPrint(Index).Visible = False
         cmdPrint(Index).Enabled = False
         
         cmdSave(Index).Visible = True
         cmdSave(Index).Enabled = True
         
         cmdCancel(Index).Visible = True
         cmdCancel(Index).Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode_EX")
   Err.Raise gErrhandler.LastErrNo, "SetMode_EX", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode, Index As Integer)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial, Ready
         Select Case Index
            Case CONST_F140_FRAME
               If iModeF143 = Initial Or iModeF143 = Ready Then
                  optSupplierTypeC.Enabled = False
                  optSupplierTypeS.Enabled = False
                  txtFineRemark.Enabled = False
               End If
            
               txtF140No.Enabled = False
               
               mskF140Date.Enabled = False
               cmdF140Date.Enabled = False
               
               txtF140Addr.Enabled = False
               txtF140Subject.Enabled = False
               txtF140Inform.Enabled = False
               
               txtF140ContactNo.Enabled = False
               txtF140FinePerDay.Enabled = False
               txtF140PayAt.Enabled = False
               txtF140AuthSection.Enabled = False
               txtF140AuthTel.Enabled = False
               
            Case CONST_F143_FRAME
               If iModeF140 = Initial Or iModeF140 = Ready Then
                  optSupplierTypeC.Enabled = False
                  optSupplierTypeS.Enabled = False
                  txtFineRemark.Enabled = False
               End If
               
               txtF143No.Enabled = False
               
               mskF143Date.Enabled = False
               cmdF143Date.Enabled = False
               
               txtF143Addr.Enabled = False
               txtF143Subject.Enabled = False
               
               txtF143Inform.Enabled = False
               
               mskConsignDate.Enabled = False
               cmdConsignDate.Enabled = False
               txtF143FinePerDay.Enabled = False
               
               mskF143StartDate.Enabled = False
               cmdF143StartDate.Enabled = False
               
               mskF143EndDate.Enabled = False
               cmdF143EndDate.Enabled = False
               
               txtF143AuthSection.Enabled = False
               txtF143AuthTel.Enabled = False

         End Select
      Case Add, Edit
         
         txtFineRemark.Enabled = True
         optSupplierTypeC.Enabled = True
         optSupplierTypeS.Enabled = True
      
         Select Case Index
            Case CONST_F140_FRAME
               txtF140No.Enabled = True
               
               mskF140Date.Enabled = True
               cmdF140Date.Enabled = True
               
               txtF140Addr.Enabled = True
               txtF140Subject.Enabled = True
               txtF140Inform.Enabled = True
               
               txtF140ContactNo.Enabled = True
               txtF140FinePerDay.Enabled = True
               txtF140PayAt.Enabled = True
               txtF140AuthSection.Enabled = True
               txtF140AuthTel.Enabled = True
               
               mLock.UnlockUI
               If txtF140No.Visible And txtF140No.Enabled Then
                  txtF140No.SetFocus
               End If
            
            Case CONST_F143_FRAME
               txtF143No.Enabled = True
               
               mskF143Date.Enabled = True
               cmdF143Date.Enabled = True
               
               txtF143Addr.Enabled = True
               txtF143Subject.Enabled = True
               
               txtF143Inform.Enabled = True
               
               mskConsignDate.Enabled = True
               cmdConsignDate.Enabled = True
               txtF143FinePerDay.Enabled = True
               
               mskF143StartDate.Enabled = True
               cmdF143StartDate.Enabled = True
               
               mskF143EndDate.Enabled = True
               cmdF143EndDate.Enabled = True
               
               txtF143AuthSection.Enabled = True
               txtF143AuthTel.Enabled = True
               
               mLock.UnlockUI
               If txtF143No.Visible And txtF143No.Enabled Then
                  txtF143No.SetFocus
               End If

               
         End Select
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

'------------------------------------------ Main Button ----------------------------------------

Private Sub cmdAdd_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case CONST_F140_FRAME
         iModeF140 = Add
         Call SetMode_EX(iModeF140, Index)
         Call SetLocalMode(iModeF140, Index)
         
         txtF140Subject.Text = "แจ้งการปรับกรณีผิดสัญญาซื้อขาย/ใบสั่งซื้อ"
      Case CONST_F143_FRAME
         iModeF143 = Add
         Call SetMode_EX(iModeF143, Index)
         Call SetLocalMode(iModeF143, Index)
         
         txtF143Subject.Text = "แจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง"
         If txtF140FinePerDay.Text <> "" Then
            txtF143FinePerDay.Text = txtF140FinePerDay.Text
         End If
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case CONST_F140_FRAME
         Call ClearF140(True)
         
         If iModeF140 = Add Then
            iModeF140 = Initial
         ElseIf iModeF140 = Edit Then
            If Not GetF140 Then GoTo BEFORE_EXIT
            iModeF140 = Ready
         End If
         
         Call SetMode_EX(iModeF140, Index)
         Call SetLocalMode(iModeF140, Index)
      Case CONST_F143_FRAME
         Call ClearF143(True)
         
         If iModeF143 = Add Then
            iModeF143 = Initial
         ElseIf iModeF143 = Edit Then
            If Not GetF143 Then GoTo BEFORE_EXIT
            iModeF143 = Ready
         End If
         
         Call SetMode_EX(iModeF143, Index)
         Call SetLocalMode(iModeF143, Index)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case CONST_F140_FRAME
         If MsgBox(GetMsg(Delete_Data_Confirm, "แบบแจ้งการปรับตามสัญญาซื้อขาย / ใบสั่งซื้อ "), _
                  vbYesNo + vbQuestion + vbDefaultButton2, _
                  MSG_TITLE_QUESTION) = vbNo _
                  Then GoTo BEFORE_EXIT
         
         If Not DeleteF140 Then GoTo BEFORE_EXIT
         Call ClearF140(True)
         
         iModeF140 = Initial
         Call SetMode_EX(iModeF140, Index)
         Call SetLocalMode(iModeF140, Index)
      
      Case CONST_F143_FRAME
         If MsgBox(GetMsg(Delete_Data_Confirm, "แบบการแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง / ใบสั่งจ้าง "), _
                  vbYesNo + vbQuestion + vbDefaultButton2, _
                  MSG_TITLE_QUESTION) = vbNo _
                  Then GoTo BEFORE_EXIT

         If Not DeleteF143 Then GoTo BEFORE_EXIT
         Call ClearF143(True)
         
         iModeF143 = Initial
         Call SetMode_EX(iModeF143, Index)
         Call SetLocalMode(iModeF143, Index)
   End Select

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

Private Sub cmdEdit_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case CONST_F140_FRAME
         iModeF140 = Edit
         Call SetMode_EX(iModeF140, Index)
         Call SetLocalMode(iModeF140, Index)
      Case CONST_F143_FRAME
         iModeF143 = Edit
         Call SetMode_EX(iModeF143, Index)
         Call SetLocalMode(iModeF143, Index)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long
   Dim clsReport As clsReport
   
   Select Case Index
      Case CONST_F140_FRAME
         Set clsReport = New clsRptEMSFA02
         Load frmPreview
         Set clsReport.VSPrinter = frmPreview.mSVSP
         Call clsReport.AddParam(mF140ID, "F140_ID")
         
      Case CONST_F143_FRAME
         Set clsReport = New clsRptEMSFA03
         Load frmPreview
         Set clsReport.VSPrinter = frmPreview.mSVSP
         Call clsReport.AddParam(mF143ID, "F143_ID")
         
   End Select

   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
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

Private Sub cmdSave_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case CONST_F140_FRAME
         If Not ValidateF140Data Then GoTo BEFORE_EXIT
         
         If iModeF140 = Add Then
            If Not InsertF140 Then GoTo BEFORE_EXIT
         ElseIf iModeF140 = Edit Then
            If Not UpdateF140 Then GoTo BEFORE_EXIT
         End If
         
         Call ClearF140
         If Not GetF140 Then GoTo BEFORE_EXIT
         
         iModeF140 = Ready
         Call SetMode_EX(iModeF140, Index)
         Call SetLocalMode(iModeF140, Index)
         
      Case CONST_F143_FRAME
         If Not ValidateF143Data Then GoTo BEFORE_EXIT
         
         If iModeF143 = Add Then
            If Not InsertF143 Then GoTo BEFORE_EXIT
         ElseIf iModeF143 = Edit Then
            If Not UpdateF143 Then GoTo BEFORE_EXIT
         End If
         
         Call ClearF143
         If Not GetF143 Then GoTo BEFORE_EXIT
         
         iModeF143 = Ready
         Call SetMode_EX(iModeF143, Index)
         Call SetLocalMode(iModeF143, Index)
         
   End Select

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

'--------------------------- Select DATE ------------------------------------

Private Sub cmdF140Date_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskF140Date)
   If mskF140Date.Visible And mskF140Date.Enabled Then
      mskF140Date.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdF140Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConsignDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskConsignDate)
   If mskConsignDate.Visible And mskConsignDate.Enabled Then
      mskConsignDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdConsignDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF143Date_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskF143Date)
   If mskF143Date.Visible And mskF143Date.Enabled Then
      mskF143Date.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdF143Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF143StartDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskF143StartDate)
   If mskF143StartDate.Visible And mskF143StartDate.Enabled Then
      mskF143StartDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdF143StartDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF143EndDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskF143EndDate)
   If mskF143EndDate.Visible And mskF143EndDate.Enabled Then
      mskF143EndDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdF143EndDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-----------------------------------------------------------------------------------

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID

   cmdAdd(CONST_F140_FRAME).tag = "F140_ADD"
   cmdEdit(CONST_F140_FRAME).tag = "F140_EDIT"
   cmdDelete(CONST_F140_FRAME).tag = "F140_DELETE"
   cmdPrint(CONST_F140_FRAME).tag = "F140_PRINT"

   cmdAdd(CONST_F143_FRAME).tag = "F143_ADD"
   cmdEdit(CONST_F143_FRAME).tag = "F143_EDIT"
   cmdDelete(CONST_F143_FRAME).tag = "F143_DELETE"
   cmdPrint(CONST_F143_FRAME).tag = "F143_PRINT"
   
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty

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

   Set mLock = Nothing
   Set frmEMSSA16 = Nothing

   If Not mParentForm Is Nothing Then
      mParentForm.Show
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF140Date_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskF140Date)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF140Date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF143FinePerDay_Change()
On Error GoTo ErrHandle

   If txtF143FinePerDay.Text = "" Then
      txtF143TotalFine.Text = ""
      GoTo BEFORE_EXIT
   End If
   Call RefreshFineAmount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF143FinePerDay_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskConsignDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskConsignDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskConsignDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF143Date_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskF143Date)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF143Date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF143StartDate_Change()
On Error GoTo ErrHandle

   Call RefreshFineAmount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF143StartDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF143EndDate_Change()
On Error GoTo ErrHandle

   Call RefreshFineAmount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF143EndDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF143EndDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskF143EndDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF143EndDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF143StartDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskF143StartDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF143StartDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tbMainTab_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case CONST_F140_FRAME
         fraF140.Visible = True
         fraF143.Visible = False
      Case CONST_F143_FRAME
         fraF140.Visible = False
         fraF143.Visible = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "tbMainTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
