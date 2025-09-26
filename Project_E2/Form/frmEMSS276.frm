VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS276 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7665
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7665
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdAct 
      Caption         =   "ยืนยัน"
      Height          =   375
      Index           =   5
      Left            =   6890
      TabIndex        =   92
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   97
      Top             =   -90
      Width           =   11700
      Begin VB.CheckBox chkApprFlag 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ไม่อนุญาต"
         Enabled         =   0   'False
         Height          =   285
         Index           =   1
         Left            =   8730
         TabIndex        =   10
         Top             =   585
         Width           =   1320
      End
      Begin VB.CheckBox chkApprFlag 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อนุญาต"
         Enabled         =   0   'False
         Height          =   285
         Index           =   0
         Left            =   7800
         TabIndex        =   9
         Top             =   585
         Width           =   915
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   345
         Left            =   180
         TabIndex        =   98
         Top             =   6375
         Width           =   11415
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   80
            TabStop         =   0   'False
            Top             =   15
            Width           =   1875
            _ExtentX        =   3307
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   82
            TabStop         =   0   'False
            Top             =   15
            Width           =   1890
            _ExtentX        =   3334
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6495
            TabIndex        =   84
            TabStop         =   0   'False
            Top             =   15
            Width           =   1875
            _ExtentX        =   3307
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9585
            TabIndex        =   86
            TabStop         =   0   'False
            Top             =   15
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Index           =   0
            Left            =   60
            TabIndex        =   79
            Top             =   15
            Width           =   555
         End
         Begin VB.Label lblCreateDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2760
            TabIndex        =   81
            Top             =   15
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8550
            TabIndex        =   85
            Top             =   15
            Width           =   990
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5775
            TabIndex        =   83
            Top             =   15
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5400
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton cmdDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3225
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   4230
         TabIndex        =   4
         Top             =   240
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRentOrgCode 
         Height          =   315
         Left            =   7815
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   240
         Width           =   585
         _ExtentX        =   1032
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
      Begin EMS.SmartTextBox txtRentOrgName 
         Height          =   315
         Left            =   8430
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   240
         Width           =   3000
         _ExtentX        =   5292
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
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1155
         TabIndex        =   1
         Top             =   240
         Width           =   2025
         _ExtentX        =   3572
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
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   375
         Left            =   135
         TabIndex        =   101
         Top             =   780
         Width           =   6615
         _ExtentX        =   11668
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   5205
         Index           =   0
         Left            =   90
         TabIndex        =   11
         Top             =   1140
         Width           =   11475
         Begin VB.Frame fraEquipDetail 
            BackColor       =   &H00E8EFE0&
            Height          =   2835
            Left            =   90
            TabIndex        =   13
            Top             =   2280
            Width           =   11295
            Begin VB.CommandButton cmdEquipWorkOrg 
               Caption         =   "..."
               Height          =   300
               Left            =   2505
               Style           =   1  'Graphical
               TabIndex        =   42
               TabStop         =   0   'False
               Top             =   1650
               Width           =   315
            End
            Begin EMS.SmartTextBox txtEquipRentTime 
               Height          =   315
               Index           =   1
               Left            =   8520
               TabIndex        =   32
               Top             =   930
               Width           =   495
               _ExtentX        =   873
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
            Begin EMS.SmartTextBox txtEquipWorkOrgName 
               Height          =   315
               Left            =   2850
               TabIndex        =   43
               TabStop         =   0   'False
               Top             =   1650
               Width           =   3810
               _ExtentX        =   6720
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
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
            Begin EMS.SmartTextBox txtEquipOrgName 
               Height          =   315
               Left            =   5700
               TabIndex        =   18
               TabStop         =   0   'False
               Top             =   210
               Width           =   3330
               _ExtentX        =   5874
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
            Begin EMS.SmartTextBox txtEquipOrgCode 
               Height          =   315
               Left            =   4920
               TabIndex        =   17
               TabStop         =   0   'False
               Top             =   210
               Width           =   735
               _ExtentX        =   1296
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
            Begin VB.CommandButton cmdEquipAct 
               Caption         =   "คัดลอกรายการ"
               Height          =   300
               Index           =   0
               Left            =   9825
               TabIndex        =   59
               TabStop         =   0   'False
               Top             =   210
               Width           =   1425
            End
            Begin VB.CommandButton cmdEquipRentDetail 
               Caption         =   "รายละเอียดค่าเช่า"
               Height          =   300
               Left            =   9825
               TabIndex        =   63
               Top             =   2400
               Width           =   1425
            End
            Begin VB.ComboBox cboEquipUseType 
               Height          =   315
               ItemData        =   "frmEMSS276.frx":0000
               Left            =   30
               List            =   "frmEMSS276.frx":0002
               Style           =   2  'Dropdown List
               TabIndex        =   28
               Top             =   2460
               Visible         =   0   'False
               Width           =   315
            End
            Begin VB.ComboBox cboEquipRentType 
               Height          =   315
               Left            =   1710
               Style           =   2  'Dropdown List
               TabIndex        =   20
               Top             =   570
               Width           =   1740
            End
            Begin VB.CommandButton cmdEquipAct 
               Caption         =   "เพิ่มรายการ"
               Height          =   300
               Index           =   1
               Left            =   9825
               TabIndex        =   60
               Top             =   570
               Width           =   1425
            End
            Begin VB.CommandButton cmdEquipAct 
               Caption         =   "แก้ไขรายการ"
               Height          =   300
               Index           =   2
               Left            =   9825
               TabIndex        =   61
               Top             =   930
               Width           =   1425
            End
            Begin VB.CommandButton cmdEquipAct 
               Caption         =   "ลบรายการ"
               Height          =   300
               Index           =   3
               Left            =   9825
               TabIndex        =   62
               Top             =   1290
               Width           =   1425
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   2
               Left            =   9060
               Style           =   1  'Graphical
               TabIndex        =   26
               TabStop         =   0   'False
               Top             =   570
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   1
               Left            =   6105
               Style           =   1  'Graphical
               TabIndex        =   23
               TabStop         =   0   'False
               Top             =   570
               Width           =   315
            End
            Begin VB.CommandButton cmdEquipDohNo 
               Caption         =   "..."
               Height          =   300
               Left            =   3450
               Style           =   1  'Graphical
               TabIndex        =   15
               TabStop         =   0   'False
               Top             =   210
               Width           =   315
            End
            Begin VB.CheckBox chkEquipDriveFlag 
               BackColor       =   &H00E8EFE0&
               Caption         =   "อัตราพนักงานขับ/ควบคุม"
               Height          =   255
               Left            =   1710
               TabIndex        =   47
               Top             =   2010
               Width           =   2130
            End
            Begin MSMask.MaskEdBox mskEquipDohNo 
               Height          =   300
               Left            =   1710
               TabIndex        =   14
               Top             =   210
               Width           =   1740
               _ExtentX        =   3069
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   12
               Mask            =   "##-####-##-#"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtEquipRentTime 
               Height          =   315
               Index           =   0
               Left            =   7260
               TabIndex        =   30
               Top             =   930
               Width           =   540
               _ExtentX        =   953
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   999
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   1
               Left            =   4920
               TabIndex        =   22
               Top             =   570
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   2
               Left            =   7890
               TabIndex        =   25
               Top             =   570
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtEquipRentRate 
               Height          =   315
               Left            =   7890
               TabIndex        =   38
               TabStop         =   0   'False
               Top             =   1290
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               InputStyle      =   3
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
            Begin EMS.SmartTextBox txtEquipRentAmt 
               Height          =   315
               Left            =   7890
               TabIndex        =   45
               TabStop         =   0   'False
               Top             =   1650
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               InputStyle      =   3
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtEquipTransport 
               Height          =   315
               Left            =   1710
               TabIndex        =   54
               Top             =   2370
               Width           =   4980
               _ExtentX        =   8784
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
            Begin EMS.SmartTextBox txtEquipRentGroupCode 
               Height          =   315
               Left            =   1710
               TabIndex        =   35
               TabStop         =   0   'False
               Top             =   1290
               Width           =   735
               _ExtentX        =   1296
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
            Begin EMS.SmartTextBox txtEquipRentGroupName 
               Height          =   315
               Left            =   2480
               TabIndex        =   36
               TabStop         =   0   'False
               Top             =   1290
               Width           =   4185
               _ExtentX        =   7382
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
            Begin EMS.SmartTextBox txtEquipDriveRate 
               Height          =   315
               Left            =   3915
               TabIndex        =   48
               TabStop         =   0   'False
               Top             =   2010
               Width           =   1140
               _ExtentX        =   2011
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
            Begin EMS.SmartTextBox txtEquipSumRent 
               Height          =   315
               Left            =   7890
               TabIndex        =   56
               TabStop         =   0   'False
               Top             =   2370
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               InputStyle      =   3
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtEquipDriveAmt 
               Height          =   315
               Left            =   7890
               TabIndex        =   51
               TabStop         =   0   'False
               Top             =   2010
               Width           =   1140
               _ExtentX        =   2011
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
            Begin MSMask.MaskEdBox mskEquipWorkOrg 
               Height          =   300
               Left            =   1710
               TabIndex        =   41
               Top             =   1650
               Width           =   765
               _ExtentX        =   1349
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.CommandButton cmdEquipSave 
               Caption         =   "บันทึกรายการ"
               Height          =   300
               Left            =   9450
               TabIndex        =   102
               TabStop         =   0   'False
               Top             =   210
               Width           =   1425
            End
            Begin VB.CommandButton cmdEquipCancel 
               Caption         =   "ยกเลิกรายการ"
               Height          =   300
               Left            =   9450
               TabIndex        =   103
               TabStop         =   0   'False
               Top             =   570
               Width           =   1425
            End
            Begin EMS.SmartTextBox txtEquipWorkTypeName 
               Height          =   315
               Left            =   2480
               TabIndex        =   104
               TabStop         =   0   'False
               Top             =   930
               Width           =   3585
               _ExtentX        =   6324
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
            Begin EMS.SmartTextBox txtEquipWorkTypeCode 
               Height          =   315
               Left            =   1710
               TabIndex        =   105
               TabStop         =   0   'False
               Top             =   930
               Width           =   735
               _ExtentX        =   1296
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
            Begin VB.Label lblEquipRentTime 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   2
               Left            =   9075
               TabIndex        =   33
               Top             =   960
               Width           =   495
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ต้องการใช้ถึงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   2
               Left            =   6530
               TabIndex        =   24
               Top             =   600
               Width           =   1335
            End
            Begin VB.Label lblDate 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ต้องการใช้"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   1
               Left            =   3780
               TabIndex        =   21
               Top             =   600
               Width           =   1095
            End
            Begin VB.Label lblEquipOrgCode 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์ฯต้นสังกัด"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3720
               TabIndex        =   16
               Top             =   210
               Width           =   1155
            End
            Begin VB.Label lblEquipDriveAmt 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าพนักงานขับ/ควบคุม"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   6285
               TabIndex        =   50
               Top             =   2010
               Width           =   1575
            End
            Begin VB.Label lblEquipDriveAmt 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   9075
               TabIndex        =   52
               Top             =   2010
               Width           =   285
            End
            Begin VB.Label lblEquipRentGroup 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัส-กลุ่มเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   90
               TabIndex        =   34
               Top             =   1290
               Width           =   1575
            End
            Begin VB.Label lblEquipRentType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทค่าเช่า"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   675
               TabIndex        =   19
               Top             =   570
               Width           =   990
            End
            Begin VB.Label lblEquipTransport 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ/จัดส่งโดย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   270
               TabIndex        =   53
               Top             =   2370
               Width           =   1395
            End
            Begin VB.Label lblEquipWorkOrg 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "พื้นที่ปฏิบัติงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   270
               TabIndex        =   40
               Top             =   1650
               Width           =   1395
            End
            Begin VB.Label lblEquipRentRate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "อัตราค่าเช่า"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   0
               Left            =   7005
               TabIndex        =   37
               Top             =   1290
               Width           =   855
            End
            Begin VB.Label lblEquipRentRate 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   315
               Index           =   1
               Left            =   9075
               TabIndex        =   39
               Top             =   1290
               Width           =   855
            End
            Begin VB.Label lblEquipRentAmt 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่า"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   0
               Left            =   7125
               TabIndex        =   44
               Top             =   1650
               Width           =   525
            End
            Begin VB.Label lblEquipRentAmt 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   315
               Index           =   1
               Left            =   9075
               TabIndex        =   46
               Top             =   1650
               Width           =   375
            End
            Begin VB.Label lblEquipUseType 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   27
               Top             =   930
               Width           =   1155
            End
            Begin VB.Label lblEquipRentTime 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ระยะเวลาที่ใช้"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   0
               Left            =   6120
               TabIndex        =   29
               Top             =   960
               Width           =   1095
            End
            Begin VB.Label lblEquipDohNo 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขเครื่องจักรกล"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   90
               TabIndex        =   57
               Top             =   210
               Width           =   1575
            End
            Begin VB.Label lblEquipRentTime 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   1
               Left            =   7920
               TabIndex        =   31
               Top             =   960
               Width           =   585
            End
            Begin VB.Label lblEquipDriveRate 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5115
               TabIndex        =   49
               Top             =   2010
               Width           =   285
            End
            Begin VB.Label lblEquipSumRent 
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   315
               Index           =   1
               Left            =   9075
               TabIndex        =   58
               Top             =   2370
               Width           =   375
            End
            Begin VB.Label lblEquipSumRent 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมทั้งหมด"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   7080
               TabIndex        =   55
               Top             =   2370
               Width           =   780
            End
         End
         Begin GridEX20.GridEX grdEquip 
            Height          =   2055
            Left            =   90
            TabIndex        =   12
            Top             =   210
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   3625
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS276.frx":0004
            FormatStyle(2)  =   "frmEMSS276.frx":0160
            FormatStyle(3)  =   "frmEMSS276.frx":0210
            FormatStyle(4)  =   "frmEMSS276.frx":02C4
            FormatStyle(5)  =   "frmEMSS276.frx":039C
            FormatStyle(6)  =   "frmEMSS276.frx":0454
            FormatStyle(7)  =   "frmEMSS276.frx":0534
            ImageCount      =   0
            PrinterProperties=   "frmEMSS276.frx":0554
         End
         Begin VB.Label Label63 
            BackColor       =   &H00FFF0E1&
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   9405
            TabIndex        =   99
            Top             =   990
            Width           =   465
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   5205
         Index           =   1
         Left            =   90
         TabIndex        =   64
         Top             =   1140
         Visible         =   0   'False
         Width           =   11475
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   4
            Left            =   7230
            Style           =   1  'Graphical
            TabIndex        =   78
            TabStop         =   0   'False
            Top             =   1275
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   2670
            Style           =   1  'Graphical
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   1260
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   1485
            TabIndex        =   70
            Top             =   1260
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSignRenterPos 
            Height          =   315
            Left            =   1485
            TabIndex        =   68
            Top             =   900
            Width           =   2925
            _ExtentX        =   5159
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtSignRenterName 
            Height          =   315
            Left            =   1485
            TabIndex        =   66
            Top             =   540
            Width           =   2925
            _ExtentX        =   5159
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Index           =   4
            Left            =   6060
            TabIndex        =   77
            Top             =   1275
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSignLessorPos 
            Height          =   315
            Left            =   6060
            TabIndex        =   75
            Top             =   915
            Width           =   2925
            _ExtentX        =   5159
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.ComboSelect cboSignLessorName 
            Height          =   315
            Left            =   6060
            TabIndex        =   73
            Top             =   540
            Width           =   2925
            _ExtentX        =   5159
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
            RoleName        =   "ผู้ตรวจทาน"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   4
            Left            =   5340
            TabIndex        =   76
            Top             =   1275
            Width           =   615
         End
         Begin VB.Label lblSignLessorPos 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   5340
            TabIndex        =   74
            Top             =   915
            Width           =   615
         End
         Begin VB.Label lblSignLessorName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุญาต"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   5100
            TabIndex        =   72
            Top             =   555
            Width           =   855
         End
         Begin VB.Label lblSignRenterPos 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   780
            TabIndex        =   67
            Top             =   900
            Width           =   615
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   3
            Left            =   780
            TabIndex        =   69
            Top             =   1260
            Width           =   615
         End
         Begin VB.Label lblSignRenterName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ขออนุญาต"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   585
            TabIndex        =   65
            Top             =   540
            Width           =   810
         End
      End
      Begin VB.Label lblRenterOrgHeader 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯ ผู้อนุญาต"
         Height          =   195
         Left            =   6660
         TabIndex        =   6
         Top             =   270
         Width           =   1110
      End
      Begin VB.Label lblDate 
         BackColor       =   &H80000014&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   3690
         TabIndex        =   3
         Top             =   240
         Width           =   555
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         Caption         =   "เลขที่ขอใช้"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   375
         TabIndex        =   0
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   96
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "เพิ่ม"
      Height          =   375
      Index           =   0
      Left            =   0
      TabIndex        =   87
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "แก้ไข"
      Height          =   375
      Index           =   1
      Left            =   1380
      TabIndex        =   88
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "ลบ"
      Height          =   375
      Index           =   2
      Left            =   2760
      TabIndex        =   89
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   94
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   95
      Top             =   6690
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "ค้นหา"
      Height          =   375
      Index           =   3
      Left            =   4140
      TabIndex        =   90
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "พิมพ์"
      Height          =   375
      Index           =   4
      Left            =   5520
      TabIndex        =   91
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Index           =   6
      Left            =   6870
      TabIndex        =   93
      Top             =   6840
      Width           =   1335
   End
   Begin VB.Label Label31 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFF0E1&
      Caption         =   "เป็นจำนวนเงิน"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   7
      Left            =   0
      TabIndex        =   100
      Top             =   0
      Width           =   1095
   End
End
Attribute VB_Name = "frmEMSS276"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS276"
Private Const SCREEN_ID = "EMSS276"
Private Const TITLE_NAME = "การขอใช้เครื่องจักรกล"
Private mSCREEN_NO As String

Private Const SERVICE_OPTION_INSERT As String = "I"
Private Const SERVICE_OPTION_UPDATE As String = "U"

Private Const EQUIP_RENT_TYPE_YEARLY As String = "A"
Private Const EQUIP_RENT_TYPE_MONTHLY As String = "M"
Private Const EQUIP_RENT_TYPE_WEEKLY As String = "W"
Private Const EQUIP_RENT_TYPE_DAILY As String = "D"
Private Const EQUIP_RENT_TYPE_HOURLY As String = "H"

Private Const EQUIP_USE_TYPE_CODE_I As String = "I"   'งานกรมทางหลวง
Private Const EQUIP_USE_TYPE_CODE_O As String = "O"   'งานนอกกรมทางหลวง
Private Const EQUIP_USE_TYPE_CODE_F As String = "F"   'งานเงินทุน

Private Const FLAG_RATE_DOH_I As String = "I"
Private Const FLAG_RATE_DOH_O As String = "O"

Private Const FLAG_FOR_DOH_ORG_Y As String = "Y"
Private Const FLAG_FOR_DOH_ORG_N As String = "N"

Private Const FLAG_APPR_O As String = "O"    'จัดทำข้อมูล
Private Const FLAG_APPR_Y As String = "Y"    'ผ่านการอนุมัติแล้ว
Private Const FLAG_APPR_N As String = "N"    'ยังไม่ผ่านการอนุมัติ

Private Const FLAG_CONSIGN_Y As String = "Y" 'ส่วนกลางเป็นผู้อนุมัติ
Private Const FLAG_CONSIGN_N As String = "N" 'ระดับสำนักงานเป็นผู้อนุมัติ

Private Const CONST_MSK_DOC_DATE = 0
Private Const CONST_MSK_CON_EFF_DATE = 1
Private Const CONST_MSK_CON_END_DATE = 2
Private Const CONST_MSK_SIGN_RENTER_DATE = 3
Private Const CONST_MSK_SIGN_LESSOR_DATE = 4

Private Const CONST_EQUIP_RENT_GROUP = 0        'รหัส -กลุ่มเครื่องจักรกล
Private Const CONST_EQUIP_DOH_NO = 1            'หมายเลขเครื่องจักรกล
Private Const CONST_EQUIP_RENT_ORG = 2          'ศูนย์เครื่องจักรกลต้นสังกัด
Private Const CONST_EQUIP_CON_EFF_DATE = 3      'วันที่ต้องการใช้
Private Const CONST_EQUIP_CON_END_DATE = 4      'ต้องการเช่าถึง
Private Const CONST_EQUIP_RENT_TIME = 5         'ระยะเวลาเช่า
Private Const CONST_EQUIP_RENT_RATE = 6         'อัตราค่าเช่า
Private Const CONST_EQUIP_DRIVE_AMT = 7         'ค่าคนขับ/ควบคุม
Private Const CONST_EQUIP_SUM_RENT = 8          'รวมทั้งหมด
Private Const CONST_EQUIP_WORK_TYPE = 9         'ประเภทงาน
Private Const CONST_EQUIP_COL_COUNT = 10

Private Type tEquipInfo
   'tEquipInfo_DohNo
   sDohId As String
   sDohNo As String
   sEqDohNo As String
   sEqTypeCode As String
   sRentGroupCode As String
   sRentGroupName As String
   sOwnOrgId As String
   sOwnOrgCode As String
   sOwnOrgName As String
   
   'tEquipInfo_RentRate
   sDriveRate As String
   sRateBookType As String
   sRateBookName As String
   sRentRate As String
   sRateStepNo As String
   sRateDocNo As String
   sMonthRateStep As String
   
   'tEquipInfo_RentTime
   sConEffDate As String
   sConEndDate As String
   sRentTime As String
   dRentTime As Double
   nMonths As Long
   nWeeks As Long
   nDays As Long
   nHours As Long
   
   'tEquipInfo_RentAmt
   sRentAmt As String
   bDriveFlag As Boolean
   sDriveAmt As String
   sSumRent As String
   
   sRentTypeCode As String
   sWorkTypeCode As String
   sWorkTypeName As String
   sWorkOrgId As String
   sWorkOrgCode As String
   sWorkOrgName As String
   sWorkPlace As String
   sTransport As String
   sUseTypeCode As String
   sUseTypeName As String
   sDisposalFlag As String
End Type

Private Type tEquipRentInfo
   sRentId As String
   sDocNo As String
   sDocDate As String
   sFlagForDohOrg As String
   sFlagConsign As String
   sFlagAppr As String
   
   sRentOrgId As String
   sRentOrgCode As String
   sRentOrgName As String
   sRentOrgIdParent As String
   
   sRenterID As String
   sRenterType As String
   sRenterCode As String
   sRenterTitleName As String
   sRenterFirstName As String
   sRenterLastName As String
   
   sRentMoneyType As String
   sRentMoneyName As String
   sInstalType As String
   bDiscountFlag As Boolean
   sDiscountPercent As String
   sDiscountAmt As String
   bBailFlag As Boolean
   sBailPercent As String
   sBailAmt As String
   sSignRenterName As String
   sSignRenterPos As String
   sSignRenterDate As String
   sSignLessorName As String
   sSignLessorPos As String
   sSignLessorDate As String
   sREMARK As String
   
   sApprOrgName As String
   sFlagRateDoh As String
   sRentAmt As String
   sDriveAmt As String
   sSumRentDriveAmt As String
   sVatPercent As String
   sVatAmt As String
   sNetRentAmt As String
   sApprUser As String
   sApprDateTime As String
   
   sCreateUser As String
   sCreateDateTime As String
   sUpdateUser As String
   sUpdateDateTime As String
   
   aEquip() As tEquipInfo
   nEquip As Long
End Type

Private m_arrEquip As CgrdArray
Private m_grdEquip As CGridEX

Private mMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private m_nLockFilling As Long
Private m_EquipRent As tEquipRentInfo
Private m_oldEquipRent As tEquipRentInfo
Private m_tmpEquipInfo As tEquipInfo
Private m_sSignRenterName As String
Private m_sSignRenterPos As String
Private m_sSignLessorName As String
Private m_sSignLessorPos As String
Private mDocNo As String
Private flagEMSS250 As Boolean
Private fMenu As Boolean
Private m_bFlagChange As Boolean  ' true = date change false = renttime change
Private copyClick As Boolean

Public Property Let docNo(val As String)
   mDocNo = val
End Property
Public Property Let From_EMSS250(pFrom As Boolean)
   flagEMSS250 = pFrom
End Property
Public Property Let MENU(pFrom As Boolean)
   fMenu = pFrom
End Property

Private Sub cboSignLessorName_Change()
On Error GoTo ErrHandle
   txtSignLessorPos.Text = cboSignLessorName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignLessorName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignLessorName_Click()
On Error GoTo ErrHandle

   txtSignLessorPos.Text = cboSignLessorName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignLessorName_Click")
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
   cmdAct(0).tag = "ADD"
   cmdAct(1).tag = "EDIT"
   cmdAct(2).tag = "DELETE"
   cmdAct(3).tag = "SEARCH"
   cmdAct(4).tag = "PRINT"
   cmdAct(5).tag = "APPROVE"
   cmdAct(6).tag = "CANCEL"
   cmdDocNo.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True, True)

   fraTab(0).BackColor = COLOR_TAB_PANEL
   fraTab(1).BackColor = COLOR_TAB_PANEL
   fraEquipDetail.BackColor = COLOR_TAB_PANEL

   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(4).Picture = LoadResPicture("CALENDAR", 0)

   cmdEquipSave.Left = cmdEquipAct(0).Left
   cmdEquipSave.top = cmdEquipAct(0).top
   cmdEquipCancel.Left = cmdEquipAct(1).Left
   cmdEquipCancel.top = cmdEquipAct(1).top
   cmdAct(6).Left = cmdAct(5).Left
   cmdAct(6).top = cmdAct(5).top

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskEquipDohNo.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskEquipDohNo.Mask = gConstMachineMask8
   End If

   'Init tab
   stbDetail.AddMenu "เครื่องจักรกล"
   stbDetail.AddMenu "ลงชื่อขอใช้"
   stbDetail.ShowMenu
   stbDetail.Selected(0) = True
   
   'Init Grid
   Call InitGrdEquip
   
   If Not E2_GetPersonEquipRent(RENT_TYPE_M, m_sSignRenterName, m_sSignRenterPos, m_sSignLessorName, m_sSignLessorPos) Then GoTo BEFORE_EXIT
  
   'Init Combo
   initCombo
   
   cboSignLessorName.Clone = gCboOfficer
   cboSignLessorName.LockLevel = cbsOffice
   
   copyClick = False
   
   If mDocNo <> "" Then
      Dim pEquipRent As tEquipRentInfo
      If Not E2_GetEquipRent(mDocNo, RENT_TYPE_M, pEquipRent) Then
         GoTo BEFORE_EXIT
      End If
      Call FillEquipRent(pEquipRent, bFillDocNo:=True)
      Call SetMode(Initial)
      If Not flagEMSS250 Then
         cmdAct(0).Visible = False
         cmdAct(1).Visible = False
         cmdAct(2).Visible = False
         cmdAct(3).Visible = False
         cmdAct(4).Visible = False
         cmdAct(5).Visible = False
         cmdAct(6).Visible = False
         cmdDocNo.Enabled = False
         txtDocNo.Locked = True
      End If
      
   End If
   
BEFORE_EXIT:
   On Error Resume Next
   If mDocNo = "" Then
      Call ClearEquipRent(bClearDocNo:=True)
      Call SetMode(Initial)
   End If
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
Static bInit As Boolean

   Call Refresh_Tab_Control(Me)
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
   If Not bInit Then
      txtDocNo.SetFocus
      bInit = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set frmEMSS201 = Nothing
End Sub

Private Sub DisabledControl(ctl As control)
   Call EnabledControl(ctl, False)
End Sub
Private Sub EnabledControl(ctl As control, Optional ByVal bEnabled As Boolean = True)
   If TypeOf ctl Is ComboBox Then
      ctl.Enabled = bEnabled
      If bEnabled Then
         ctl.BackColor = &HFFFFFF
      Else
         ctl.BackColor = &HE0E0E0
      End If
      
   ElseIf TypeOf ctl Is ComboSelect Then
      ctl.Enabled = bEnabled
      If bEnabled Then
         ctl.BackColor = &HFFFFFF
      Else
         ctl.BackColor = &HE0E0E0
      End If
   
   ElseIf TypeOf ctl Is MaskEdBox Then
      ctl.Enabled = bEnabled
      If bEnabled Then
         ctl.BackColor = &HFFFFFF
      Else
         ctl.BackColor = &HE0E0E0
      End If
      
   Else
      ctl.Enabled = bEnabled
   End If
End Sub

Private Function FormatMoney(sValue As String) As String
   If Len(sValue) > 0 Then
      FormatMoney = Format$(val(sValue), "#,##0.00")
   End If
End Function

Private Function FormatInputMoney(sValue As String) As String
   If Len(sValue) > 0 Then
      FormatInputMoney = Format$(val(sValue), "0.00")
   End If
End Function

Private Function FormatPercent(sValue As String) As String
   If Len(sValue) > 0 Then
      FormatPercent = Format$(val(sValue), "0.0")
   End If
End Function

Private Function RoundMoney(ByVal sDbl As Double) As String
   RoundMoney = Format$(sDbl, "0.00")
End Function

Private Function RoundInt(ByVal sDbl As Double) As String
   RoundInt = Format$(sDbl, "0")
End Function

Private Function RoundPercent(ByVal sDbl As Double) As String
   RoundPercent = Format$(sDbl, "0.0")
End Function





Private Sub InitGrdEquip()
On Error GoTo ErrHandle
Dim aColumn() As GXColumn
Dim nColumn As Long
Dim nTotalWidth As Long

   Call Grid_Init_Default(grdEquip, False, True, True)
   
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 4, jgexAlignLeft)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "วันที่ต้องการใช้", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ต้องการเช่าถึง", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ระยะเวลาเช่า", 3, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "อัตราค่าเช่า", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าพนักงานขับ/ควบคุม", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รวมทั้งหมด", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ประเภทงาน", 2, jgexAlignCenter)
   
   nTotalWidth = 24
   
   Call CrateGrid(grdEquip, aColumn, nTotalWidth)
   
   Set m_arrEquip = New CgrdArray
   Call m_arrEquip.init(CONST_EQUIP_COL_COUNT)
   
   Set m_grdEquip = New CGridEX
   Call m_grdEquip.InitObject(grdEquip, m_arrEquip, , False)
   
   grdEquip.Columns(1).Width = 2700
   grdEquip.Columns(2).Width = 1860
   grdEquip.Columns(3).Width = 3195
   grdEquip.Columns(4).Width = 1395
   grdEquip.Columns(5).Width = 1395
   grdEquip.Columns(6).Width = 1395
   grdEquip.Columns(7).Width = 1770
   grdEquip.Columns(8).Width = 1770
   grdEquip.Columns(9).Width = 1545
   grdEquip.Columns(10).Width = 1290
   
   m_grdEquip.AutoSortColumn = False
   m_grdEquip.NotColumnResize = True
   grdEquip.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdEquip")
   Err.Raise gErrhandler.LastErrNo, "InitGrdEquip", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrdEquip()
   m_arrEquip.Clear
   Call RebindGrdEquip
End Sub
Private Sub RebindGrdEquip()
   m_grdEquip.Rebind
End Sub
Private Sub UpdateGrdEquip(ByVal Index As Long, ByRef pEquipInfo As tEquipInfo)
   Index = Index + 1
   m_arrEquip(Index, CONST_EQUIP_RENT_GROUP) = pEquipInfo.sEqTypeCode & "-" & pEquipInfo.sRentGroupCode & " " & pEquipInfo.sRentGroupName
   m_arrEquip(Index, CONST_EQUIP_DOH_NO) = Format_Machine(pEquipInfo.sDohNo)
   m_arrEquip(Index, CONST_EQUIP_RENT_ORG) = Format_Org(pEquipInfo.sOwnOrgCode) & " " & pEquipInfo.sOwnOrgName
   m_arrEquip(Index, CONST_EQUIP_CON_EFF_DATE) = pEquipInfo.sConEffDate
   m_arrEquip(Index, CONST_EQUIP_CON_END_DATE) = pEquipInfo.sConEndDate
   m_arrEquip(Index, CONST_EQUIP_RENT_TIME) = ""
   Select Case pEquipInfo.sRentTypeCode
      Case EQUIP_RENT_TYPE_MONTHLY
         m_arrEquip(Index, CONST_EQUIP_RENT_TIME) = pEquipInfo.nMonths & " เดือน "
         If pEquipInfo.nDays > 0 Then m_arrEquip(Index, CONST_EQUIP_RENT_TIME) = m_arrEquip(Index, CONST_EQUIP_RENT_TIME) & pEquipInfo.nDays & " วัน"
      Case EQUIP_RENT_TYPE_WEEKLY
         m_arrEquip(Index, CONST_EQUIP_RENT_TIME) = pEquipInfo.nWeeks & " สัปดาห์ "
         If pEquipInfo.nDays > 0 Then m_arrEquip(Index, CONST_EQUIP_RENT_TIME) = m_arrEquip(Index, CONST_EQUIP_RENT_TIME) & pEquipInfo.nDays & " วัน"
      Case EQUIP_RENT_TYPE_DAILY
         m_arrEquip(Index, CONST_EQUIP_RENT_TIME) = pEquipInfo.nDays & " วัน"
      Case EQUIP_RENT_TYPE_HOURLY
         m_arrEquip(Index, CONST_EQUIP_RENT_TIME) = pEquipInfo.nHours & " ชั่วโมง"
   End Select
   m_arrEquip(Index, CONST_EQUIP_RENT_RATE) = FormatMoney(pEquipInfo.sRentRate)
   If pEquipInfo.bDriveFlag Then
      m_arrEquip(Index, CONST_EQUIP_DRIVE_AMT) = FormatMoney(pEquipInfo.sDriveAmt)
   Else
      m_arrEquip(Index, CONST_EQUIP_DRIVE_AMT) = "-"
   End If
   m_arrEquip(Index, CONST_EQUIP_SUM_RENT) = FormatMoney(pEquipInfo.sSumRent)
   m_arrEquip(Index, CONST_EQUIP_WORK_TYPE) = pEquipInfo.sWorkTypeCode
End Sub
Private Sub AddGrdEquip(ByRef pEquipInfo As tEquipInfo)
Dim arr(0 To CONST_EQUIP_COL_COUNT - 1)
   Call m_arrEquip.Add(arr)
   Call UpdateGrdEquip(m_arrEquip.ItemCount - 1, pEquipInfo)
End Sub

Private Sub initCombo()
On Error GoTo BEFORE_EXIT
Dim i As Long

   cboEquipRentType.Clear
   cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_YEARLY)
   cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_MONTHLY)
   cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_WEEKLY)
   cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_DAILY)
   'Cancel HOURLY and Use HOURLY as OT Rate (31/7/2017)
   'cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_HOURLY)
   
   cboEquipUseType.Clear
   cboEquipUseType.AddItem GetCboEquipUseTypeName(EQUIP_USE_TYPE_CODE_I)
   cboEquipUseType.AddItem GetCboEquipUseTypeName(EQUIP_USE_TYPE_CODE_O)
   cboEquipUseType.AddItem GetCboEquipUseTypeName(EQUIP_USE_TYPE_CODE_F)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCombo")
   Err.Raise gErrhandler.LastErrNo, "InitCombo", gErrhandler.LastErrMsg
End Sub

Private Function GetFlagRateDoh() As String
   GetFlagRateDoh = FLAG_RATE_DOH_I
End Function

Private Function GetFlagForDohOrg() As String
   GetFlagForDohOrg = FLAG_FOR_DOH_ORG_Y
End Function

Private Function GetFlagConsign() As String
   GetFlagConsign = FLAG_CONSIGN_Y
End Function

Private Function GetEquipRentTypeName(ByVal sRentTypeCode As String) As String
   Select Case sRentTypeCode
      Case EQUIP_RENT_TYPE_YEARLY: GetEquipRentTypeName = "รายปี"
      Case EQUIP_RENT_TYPE_MONTHLY: GetEquipRentTypeName = "รายเดือน"
      Case EQUIP_RENT_TYPE_WEEKLY: GetEquipRentTypeName = "รายสัปดาห์"
      Case EQUIP_RENT_TYPE_DAILY: GetEquipRentTypeName = "รายวัน"
      Case EQUIP_RENT_TYPE_HOURLY: GetEquipRentTypeName = "รายชั่วโมง"
   End Select
End Function
Private Function GetCboEquipRentTypeCode() As String
   Select Case cboEquipRentType.listIndex
      Case 0: GetCboEquipRentTypeCode = EQUIP_RENT_TYPE_YEARLY
      Case 1: GetCboEquipRentTypeCode = EQUIP_RENT_TYPE_MONTHLY
      Case 2: GetCboEquipRentTypeCode = EQUIP_RENT_TYPE_WEEKLY
      Case 3: GetCboEquipRentTypeCode = EQUIP_RENT_TYPE_DAILY
      Case 4: GetCboEquipRentTypeCode = EQUIP_RENT_TYPE_HOURLY
   End Select
End Function
Private Sub SetCboEquipRentTypeCode(ByVal sRentTypeCode As String)
   Select Case sRentTypeCode
      Case EQUIP_RENT_TYPE_YEARLY: cboEquipRentType.listIndex = 0
      Case EQUIP_RENT_TYPE_MONTHLY: cboEquipRentType.listIndex = 1
      Case EQUIP_RENT_TYPE_WEEKLY: cboEquipRentType.listIndex = 2
      Case EQUIP_RENT_TYPE_DAILY: cboEquipRentType.listIndex = 3
      Case EQUIP_RENT_TYPE_HOURLY: cboEquipRentType.listIndex = 4
      Case Else
         cboEquipRentType.listIndex = -1
   End Select
End Sub

Private Function GetCboEquipUseTypeCode() As String
   Select Case cboEquipUseType.listIndex
      Case 0: GetCboEquipUseTypeCode = EQUIP_USE_TYPE_CODE_I
      Case 1: GetCboEquipUseTypeCode = EQUIP_USE_TYPE_CODE_O
      Case 2: GetCboEquipUseTypeCode = EQUIP_USE_TYPE_CODE_F
   End Select
End Function
Private Function GetCboEquipUseTypeName(ByVal sUseTypeCode As String) As String
   Select Case sUseTypeCode
      Case EQUIP_USE_TYPE_CODE_I: GetCboEquipUseTypeName = "งานกรมทางหลวง"
      Case EQUIP_USE_TYPE_CODE_O: GetCboEquipUseTypeName = "งานนอกกรมทางหลวง"
      Case EQUIP_USE_TYPE_CODE_F: GetCboEquipUseTypeName = "งานเงินทุน"
   End Select
End Function
Private Sub SetCboEquipUseTypeCode(ByVal sUseTypeCode As String)
   Select Case sUseTypeCode
      Case EQUIP_USE_TYPE_CODE_I: cboEquipUseType.listIndex = 0
      Case EQUIP_USE_TYPE_CODE_O: cboEquipUseType.listIndex = 1
      Case EQUIP_USE_TYPE_CODE_F: cboEquipUseType.listIndex = 2
      Case Else
         cboEquipUseType.listIndex = -1
   End Select
End Sub

Private Function IsFilling() As Boolean
   IsFilling = (m_nLockFilling > 0)
End Function
Private Sub LockFilling()
   m_nLockFilling = m_nLockFilling + 1
End Sub
Private Sub UnLockFilling()
   m_nLockFilling = m_nLockFilling - 1
End Sub

Private Sub SetMode(ByVal pMode As Enum_ScrMode)
Call LockFilling
On Error GoTo ErrHandle
   mMode = pMode
   Select Case pMode
   Case Enum_ScrMode.Add, Enum_ScrMode.edit
      EnabledControl txtDocNo
      cmdDocNo.Enabled = False: cmdAct(3).Enabled = False
      EnabledControl mskDate(CONST_MSK_DOC_DATE)
      EnabledControl cmdDate(CONST_MSK_DOC_DATE)
      DisabledControl chkApprFlag(0)
      DisabledControl chkApprFlag(1)
      
      EnabledControl txtSignRenterName
      EnabledControl txtSignRenterPos
      EnabledControl mskDate(CONST_MSK_SIGN_RENTER_DATE)
      EnabledControl cmdDate(CONST_MSK_SIGN_RENTER_DATE)
      
      EnabledControl cboSignLessorName
      EnabledControl txtSignLessorPos
      EnabledControl mskDate(CONST_MSK_SIGN_LESSOR_DATE)
      EnabledControl cmdDate(CONST_MSK_SIGN_LESSOR_DATE)
      
      Call OnReCalculateSumAmt
   
      cmdAct(0).Visible = False
      cmdAct(1).Visible = False
      cmdAct(2).Visible = False
      cmdAct(3).Visible = False
      cmdAct(4).Visible = False
      cmdAct(5).Visible = False
      cmdAct(6).Visible = False
      cmdExit.Visible = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
      
      Call SetSubMode(Initial)
   
   Case Enum_ScrMode.Accept
      DisabledControl txtDocNo
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag): cmdAct(3).Enabled = cBoolTag(cmdAct(3).tag)
      DisabledControl mskDate(CONST_MSK_DOC_DATE)
      DisabledControl cmdDate(CONST_MSK_DOC_DATE)
      
      chkApprFlag(0).value = vbUnchecked
      chkApprFlag(1).value = vbUnchecked
      chkApprFlag(0).Visible = True
      chkApprFlag(1).Visible = True
      EnabledControl chkApprFlag(0)
      EnabledControl chkApprFlag(1)
   
      DisabledControl txtSignRenterName
      DisabledControl txtSignRenterPos
      DisabledControl mskDate(CONST_MSK_SIGN_RENTER_DATE)
      DisabledControl cmdDate(CONST_MSK_SIGN_RENTER_DATE)
      
      DisabledControl cboSignLessorName
      DisabledControl txtSignLessorPos
      DisabledControl mskDate(CONST_MSK_SIGN_LESSOR_DATE)
      DisabledControl cmdDate(CONST_MSK_SIGN_LESSOR_DATE)
   
      cmdAct(0).Visible = False
      cmdAct(1).Visible = False
      cmdAct(2).Visible = False
      cmdAct(3).Visible = False
      cmdAct(4).Visible = False
      cmdAct(5).Visible = False
      cmdAct(6).Visible = False
      cmdExit.Visible = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
   
   Case Else
      EnabledControl txtDocNo
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag): cmdAct(3).Enabled = cBoolTag(cmdAct(3).tag)
      DisabledControl mskDate(CONST_MSK_DOC_DATE)
      DisabledControl cmdDate(CONST_MSK_DOC_DATE)
      DisabledControl chkApprFlag(0)
      DisabledControl chkApprFlag(1)
      
      DisabledControl txtSignRenterName
      DisabledControl txtSignRenterPos
      DisabledControl mskDate(CONST_MSK_SIGN_RENTER_DATE)
      DisabledControl cmdDate(CONST_MSK_SIGN_RENTER_DATE)
      
      DisabledControl cboSignLessorName
      DisabledControl txtSignLessorPos
      DisabledControl mskDate(CONST_MSK_SIGN_LESSOR_DATE)
      DisabledControl cmdDate(CONST_MSK_SIGN_LESSOR_DATE)
   
      cmdAct(0).Visible = True
      cmdAct(1).Visible = True
      cmdAct(2).Visible = True
      cmdAct(3).Visible = True
      cmdAct(4).Visible = True
      cmdAct(5).Visible = False
      cmdAct(6).Visible = False
      cmdExit.Visible = True
      cmdSave.Visible = False
      cmdCancel.Visible = False
   
      If Len(m_EquipRent.sRentId) Then
         Select Case m_EquipRent.sFlagAppr
            Case FLAG_APPR_O
               cmdAct(1).Enabled = cBoolTag(cmdAct(1).tag)
               cmdAct(2).Enabled = cBoolTag(cmdAct(2).tag)
               cmdAct(5).Enabled = cBoolTag(cmdAct(5).tag)
               cmdAct(5).Visible = True
            Case FLAG_APPR_Y, FLAG_APPR_N
               cmdAct(1).Enabled = False
               cmdAct(2).Enabled = False
               cmdAct(1).Visible = False
               cmdAct(2).Visible = False
               cmdAct(6).Enabled = cBoolTag(cmdAct(6).tag)
               cmdAct(6).Visible = True
         End Select
         cmdAct(4).Enabled = cBoolTag(cmdAct(4).tag)
      Else
      
         cmdAct(1).Enabled = False
         cmdAct(2).Enabled = False
         cmdAct(4).Enabled = False
         cmdAct(5).Enabled = False
         
         cmdAct(1).Visible = False
         cmdAct(2).Visible = False
         cmdAct(4).Visible = False
         cmdAct(5).Visible = False
         
         cmdAct(5).Visible = True
      End If
      
      cmdAct(0).Enabled = cBoolTag(cmdAct(0).tag)
      Call SetSubMode(Initial)
   End Select

BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "SetMode")
   Err.Raise gErrhandler.LastErrNo, "SetMode", gErrhandler.LastErrMsg
End Sub

Private Sub FillEquipRent(ByRef pEquipRent As tEquipRentInfo, Optional ByVal bFillDocNo As Boolean = True)
Call LockFilling
On Error GoTo ErrHandle
Dim arr() As String
Dim i As Long
Dim n As Long
Dim mEquipcount As Long
   If copyClick Then
         n = m_EquipRent.nEquip + pEquipRent.nEquip
         mEquipcount = m_EquipRent.nEquip
         m_EquipRent.nEquip = n
         ReDim Preserve m_EquipRent.aEquip(n)
         For i = 0 To pEquipRent.nEquip - 1
               m_EquipRent.aEquip(mEquipcount + i) = pEquipRent.aEquip(i)
         Next
   Else
      m_EquipRent = pEquipRent
   End If
   
   If bFillDocNo Then
      If copyClick Then
'         txtDocNo.Text = ""
      Else
         txtDocNo.Text = pEquipRent.sDocNo
      End If
   End If
   If copyClick Then
'      mskDate(CONST_MSK_DOC_DATE).Text = Nvl(ThaiDate(""), gConstMskDate)
   Else
      mskDate(CONST_MSK_DOC_DATE).Text = Nvl(ThaiDate(pEquipRent.sDocDate), gConstMskDate)
   End If
   
   If copyClick Then

   Else
      Select Case pEquipRent.sFlagAppr
         Case FLAG_APPR_N, FLAG_APPR_Y
            If pEquipRent.sFlagAppr = FLAG_APPR_Y Then
               chkApprFlag(0).value = vbChecked
               chkApprFlag(1).value = vbUnchecked
            Else
               chkApprFlag(0).value = vbUnchecked
               chkApprFlag(1).value = vbChecked
            End If
            
            chkApprFlag(0).Visible = True
            chkApprFlag(1).Visible = True
         
         Case Else
            chkApprFlag(0).Visible = False
            chkApprFlag(1).Visible = False
      End Select
   End If
   
   If copyClick Then
   
   Else
      txtRentOrgCode.Text = Format_Org(pEquipRent.sRentOrgCode)
      txtRentOrgName.Text = pEquipRent.sRentOrgName
      txtCreateUser.Text = pEquipRent.sCreateUser
      txtCreateDate.Text = ThaiDate(pEquipRent.sCreateDateTime)
      txtUpdateUser.Text = pEquipRent.sUpdateUser
      txtUpdateDate.Text = ThaiDate(pEquipRent.sUpdateDateTime)
   End If
   
   
   If copyClick And mMode = Add Then
      txtCreateUser.Text = ""
      txtCreateDate.Text = ""
      txtUpdateUser.Text = ""
      txtUpdateDate.Text = ""
   End If
   
   '=== Tab1 ===
   If Not copyClick Then
      m_arrEquip.Clear
   End If
   For i = 0 To pEquipRent.nEquip - 1
      Call AddGrdEquip(pEquipRent.aEquip(i))
   Next
   Call RebindGrdEquip
   Call OnGrdEquipRowChanged
   
   '=== Tab2 ===
   If copyClick Then
   
   Else
      txtSignRenterName.Text = pEquipRent.sSignRenterName
      txtSignRenterPos.Text = pEquipRent.sSignRenterPos
      mskDate(CONST_MSK_SIGN_RENTER_DATE).Text = Nvl(ThaiDate(pEquipRent.sSignRenterDate), gConstMskDate)
      
      cboSignLessorName.Text = pEquipRent.sSignLessorName
      txtSignLessorPos.Text = pEquipRent.sSignLessorPos
      mskDate(CONST_MSK_SIGN_LESSOR_DATE).Text = Nvl(ThaiDate(pEquipRent.sSignLessorDate), gConstMskDate)
   End If
   
'   If copyClick And mMode = Add Then
'      txtSignRenterName.Text = ""
'      txtSignRenterPos.Text = ""
'      mskDate(CONST_MSK_SIGN_RENTER_DATE).Text = Nvl(ThaiDate(""), gConstMskDate)
'
'      cboSignLessorName.Text = ""
'      txtSignLessorPos.Text = ""
'      mskDate(CONST_MSK_SIGN_LESSOR_DATE).Text = Nvl(ThaiDate(""), gConstMskDate)
'   End If
  
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "FillEquipRent")
   Err.Raise gErrhandler.LastErrNo, "FillEquipRent", gErrhandler.LastErrMsg
End Sub

Private Sub ClearEquipRent(Optional ByVal pMode As Enum_ScrMode = Initial, Optional ByVal bClearDocNo As Boolean = True)
On Error GoTo ErrHandle
Dim pEquipRent As tEquipRentInfo
   If pMode = Add Then
      pEquipRent.sRentOrgId = gUser.ORG_ID
      pEquipRent.sRentOrgCode = gUser.ORG_FULLCODE
      pEquipRent.sRentOrgName = gUser.ORG_NAME
      pEquipRent.sRentOrgIdParent = gUser.Parent_Org_ID
      pEquipRent.sSignRenterName = m_sSignRenterName
      pEquipRent.sSignRenterPos = m_sSignRenterPos
      pEquipRent.sSignLessorName = m_sSignLessorName
      pEquipRent.sSignLessorPos = m_sSignLessorPos
   End If
   Call FillEquipRent(pEquipRent, bClearDocNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearEquipRent")
   Err.Raise gErrhandler.LastErrNo, "ClearEquipRent", gErrhandler.LastErrMsg
End Sub

Private Sub SetSubMode(ByVal pSubMode As Enum_ScrMode)
On Error GoTo ErrHandle
   mSubMode = pSubMode
   Select Case pSubMode
   Case Enum_ScrMode.Add, Enum_ScrMode.edit
      EnabledControl mskEquipDohNo
      EnabledControl cmdEquipDohNo
      EnabledControl cboEquipRentType
      EnabledControl mskDate(CONST_MSK_CON_EFF_DATE)
      EnabledControl cmdDate(CONST_MSK_CON_EFF_DATE)
      EnabledControl mskDate(CONST_MSK_CON_END_DATE)
      EnabledControl cmdDate(CONST_MSK_CON_END_DATE)
      EnabledControl cboEquipUseType
      EnabledControl txtEquipRentTime(0), (Len(txtEquipRentTime(0).tag) > 0)
      EnabledControl txtEquipRentTime(1), (Len(txtEquipRentTime(1).tag) > 0)
      EnabledControl mskEquipWorkOrg
      EnabledControl cmdEquipWorkOrg
      EnabledControl chkEquipDriveFlag
      EnabledControl txtEquipTransport
      
      cmdEquipAct(0).Visible = False
      cmdEquipAct(1).Visible = False
      cmdEquipAct(2).Visible = False
      cmdEquipAct(3).Visible = False
      cmdEquipSave.Visible = True
      cmdEquipCancel.Visible = True
      
      DisabledControl grdEquip
      
   Case Else
      DisabledControl mskEquipDohNo
      DisabledControl cmdEquipDohNo
      DisabledControl cboEquipRentType
      DisabledControl mskDate(CONST_MSK_CON_EFF_DATE)
      DisabledControl cmdDate(CONST_MSK_CON_EFF_DATE)
      DisabledControl mskDate(CONST_MSK_CON_END_DATE)
      DisabledControl cmdDate(CONST_MSK_CON_END_DATE)
      DisabledControl cboEquipUseType
      DisabledControl txtEquipRentTime(0)
      DisabledControl txtEquipRentTime(1)
      DisabledControl mskEquipWorkOrg
      DisabledControl cmdEquipWorkOrg
      DisabledControl chkEquipDriveFlag
      DisabledControl txtEquipTransport
      
      cmdEquipAct(0).Visible = True
      cmdEquipAct(1).Visible = True
      cmdEquipAct(2).Visible = True
      cmdEquipAct(3).Visible = True
      cmdEquipCancel.Visible = False
      
      Select Case mMode
         Case Enum_ScrMode.Add, Enum_ScrMode.edit
            cmdEquipAct(1).Enabled = True
            If Len(m_tmpEquipInfo.sDohId) > 0 Then
               cmdEquipAct(0).Enabled = True
               cmdEquipAct(2).Enabled = True
               cmdEquipAct(3).Enabled = True
            Else
               cmdEquipAct(0).Enabled = True
               cmdEquipAct(2).Enabled = False
               cmdEquipAct(3).Enabled = False
            End If
         Case Else
            cmdEquipAct(0).Enabled = False
            cmdEquipAct(1).Enabled = False
            cmdEquipAct(2).Enabled = False
            cmdEquipAct(3).Enabled = False
            cmdEquipRentDetail.Enabled = False
            cmdEquipSave.Visible = False
      End Select
      
      EnabledControl grdEquip
   End Select
   
   If Len(m_tmpEquipInfo.sRentRate) > 0 Then
      cmdEquipRentDetail.Enabled = True
   Else
      cmdEquipRentDetail.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubMode")
   Err.Raise gErrhandler.LastErrNo, "SetSubMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearEquipInfo(Optional ByVal pMode As Enum_ScrMode = Initial)
On Error GoTo ErrHandle
Dim pEmptyEquipInfo As tEquipInfo
   If pMode = Add Then
      pEmptyEquipInfo.sUseTypeCode = EQUIP_USE_TYPE_CODE_I
   End If
   Call FillEquipInfo(pEmptyEquipInfo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearEquipInfo")
   Err.Raise gErrhandler.LastErrNo, "ClearEquipInfo", gErrhandler.LastErrMsg
End Sub
Private Sub FillEquipInfo(ByRef pEquipInfo As tEquipInfo)
Call LockFilling
On Error GoTo ErrHandle
Dim dConEffDate As Date
Dim dConEndDate As Date
Dim nMonths As Long
Dim nWeeks As Long
Dim nDays As Long
   
   m_tmpEquipInfo = pEquipInfo
   
   If Len(pEquipInfo.sDohNo) > 0 Then
      mskEquipDohNo.Text = Format_Machine(pEquipInfo.sDohNo)
   Else
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         mskEquipDohNo.Text = gConstMachineFormat9
      Else ' นอกเงินทุน
         mskEquipDohNo.Text = gConstMachineFormat8
      End If
   End If
   txtEquipOrgCode.Text = Format_Org(pEquipInfo.sOwnOrgCode)
   txtEquipOrgName.Text = pEquipInfo.sOwnOrgName
   Call SetCboEquipRentTypeCode(pEquipInfo.sRentTypeCode)
   mskDate(CONST_MSK_CON_EFF_DATE).Text = Nvl(pEquipInfo.sConEffDate, gConstMskDate)
   mskDate(CONST_MSK_CON_END_DATE).Text = Nvl(pEquipInfo.sConEndDate, gConstMskDate)
   Call SetCboEquipUseTypeCode(pEquipInfo.sUseTypeCode)
   txtEquipWorkTypeCode.Text = pEquipInfo.sWorkTypeCode
   txtEquipWorkTypeName.Text = pEquipInfo.sWorkTypeName
   txtEquipRentGroupCode.Text = pEquipInfo.sEqTypeCode & "-" & pEquipInfo.sRentGroupCode
   txtEquipRentGroupName.Text = pEquipInfo.sRentGroupName
   txtEquipTransport.Text = pEquipInfo.sTransport
   mskEquipWorkOrg.Text = Format_Org(pEquipInfo.sWorkOrgCode)
   txtEquipWorkOrgName.Text = pEquipInfo.sWorkOrgName
   
   txtEquipRentTime(0).Text = ""
   txtEquipRentTime(1).Text = ""
   If Len(pEquipInfo.sConEffDate) > 0 And Len(pEquipInfo.sConEndDate) > 0 Then
      Select Case pEquipInfo.sRentTypeCode
         Case EQUIP_RENT_TYPE_MONTHLY, EQUIP_RENT_TYPE_YEARLY
            txtEquipRentTime(0).Text = IIf(pEquipInfo.nMonths > 0, CStr(pEquipInfo.nMonths), "")
            txtEquipRentTime(1).Text = IIf(pEquipInfo.nDays > 0, CStr(pEquipInfo.nDays), "")
         Case EQUIP_RENT_TYPE_WEEKLY
            txtEquipRentTime(0).Text = IIf(pEquipInfo.nWeeks > 0, CStr(pEquipInfo.nWeeks), "")
            txtEquipRentTime(1).Text = IIf(pEquipInfo.nDays > 0, CStr(pEquipInfo.nDays), "")
         Case EQUIP_RENT_TYPE_DAILY
            txtEquipRentTime(0).Text = IIf(pEquipInfo.nDays > 0, CStr(pEquipInfo.nDays), "")
            txtEquipRentTime(1).Text = ""
         Case EQUIP_RENT_TYPE_HOURLY
            txtEquipRentTime(0).Text = pEquipInfo.sRentTime
            txtEquipRentTime(1).Text = ""
      End Select
   End If
   
   txtEquipRentRate.Text = FormatMoney(pEquipInfo.sRentRate)
   txtEquipRentAmt.Text = FormatMoney(pEquipInfo.sRentAmt)
   If pEquipInfo.bDriveFlag Then
      chkEquipDriveFlag.value = vbChecked
      txtEquipDriveRate.Text = FormatMoney(pEquipInfo.sDriveRate)
   Else
      chkEquipDriveFlag.value = vbUnchecked
      txtEquipDriveRate.Text = ""
   End If
   txtEquipDriveAmt.Text = FormatMoney(pEquipInfo.sDriveAmt)
   txtEquipSumRent.Text = FormatMoney(pEquipInfo.sSumRent)
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "FillEquipInfo")
   Err.Raise gErrhandler.LastErrNo, "FillEquipInfo", gErrhandler.LastErrMsg
End Sub

Private Sub ClearEquipInfo_DohNo()
On Error GoTo ErrHandle

   'tEquipInfo_DohNo
   m_tmpEquipInfo.sDohId = ""
   m_tmpEquipInfo.sDohNo = ""
   m_tmpEquipInfo.sEqDohNo = ""
   m_tmpEquipInfo.sEqTypeCode = ""
   m_tmpEquipInfo.sRentGroupCode = ""
   m_tmpEquipInfo.sRentGroupName = ""
   m_tmpEquipInfo.sOwnOrgId = ""
   m_tmpEquipInfo.sOwnOrgCode = ""
   m_tmpEquipInfo.sOwnOrgName = ""

   Call FillEquipInfo_DohNo
   Call ClearEquipInfo_RentRate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearEquipInfo_DohNo")
   Err.Raise gErrhandler.LastErrNo, "ClearEquipInfo_DohNo", gErrhandler.LastErrMsg
End Sub
Private Sub FillEquipInfo_DohNo()
Call LockFilling
On Error GoTo ErrHandle

   txtEquipOrgCode.Text = Format_Org(m_tmpEquipInfo.sOwnOrgCode)
   txtEquipOrgName.Text = m_tmpEquipInfo.sOwnOrgName
   txtEquipRentGroupCode.Text = m_tmpEquipInfo.sEqTypeCode & "-" & m_tmpEquipInfo.sRentGroupCode
   txtEquipRentGroupName.Text = m_tmpEquipInfo.sRentGroupName

BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "FillEquipInfo_DohNo")
   Err.Raise gErrhandler.LastErrNo, "FillEquipInfo_DohNo", gErrhandler.LastErrMsg
End Sub

Private Sub ClearEquipInfo_RentRate()
On Error GoTo ErrHandle
   
   'tEquipInfo_RentRate
   m_tmpEquipInfo.sDriveRate = ""
   m_tmpEquipInfo.sRateBookType = ""
   m_tmpEquipInfo.sRateBookName = ""
   m_tmpEquipInfo.sRentRate = ""
   m_tmpEquipInfo.sRateStepNo = ""
   
   Call FillEquipInfo_RentRate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearEquipInfo_RentRate")
   Err.Raise gErrhandler.LastErrNo, "ClearEquipInfo_RentRate", gErrhandler.LastErrMsg
End Sub
Private Sub FillEquipInfo_RentRate()
Call LockFilling
On Error GoTo ErrHandle
   
   
   txtEquipRentRate.Text = FormatMoney(m_tmpEquipInfo.sRentRate)
   If val(chkEquipDriveFlag.value) <> 0 Then
      txtEquipDriveRate.Text = FormatMoney(m_tmpEquipInfo.sDriveRate)
   Else
      txtEquipDriveRate.Text = ""
   End If
   If m_tmpEquipInfo.sRentRate <> "" Then
      cmdEquipRentDetail.Enabled = True
   Else
      cmdEquipRentDetail.Enabled = False
   End If
   
   Call OnReCalculateRent

BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "FillEquipInfo_RentRate")
   Err.Raise gErrhandler.LastErrNo, "FillEquipInfo_RentRate", gErrhandler.LastErrMsg
End Sub

Private Sub OnMskDateConEffDateChanged(Optional ByVal bValidate As Boolean = True)
Call LockFilling
On Error GoTo ErrHandle
Dim sConEffDate As String
Dim sRentTypeCode As String
Dim sFlagRateDoh As String

   Call ClearEquipInfo_RentRate

   If bValidate Then
      If Not Validate_Date(mskDate(CONST_MSK_CON_EFF_DATE), True, , lblDate(CONST_MSK_CON_EFF_DATE), , False) Then
         mLock.UnlockUI
         mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Date(mskDate(CONST_MSK_CON_END_DATE), False, , lblDate(CONST_MSK_CON_END_DATE), , False) Then
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sConEffDate = DateDMY2YMD(mskDate(CONST_MSK_CON_EFF_DATE).Text)
   sRentTypeCode = GetCboEquipRentTypeCode
   sFlagRateDoh = GetFlagRateDoh()
   If Len(m_tmpEquipInfo.sDohId) And Len(sConEffDate) > 0 And Len(sConEffDate) > 0 And Len(sFlagRateDoh) > 0 Then
      If Not E2_GetCurrRentRate(m_tmpEquipInfo, sConEffDate, sRentTypeCode, sFlagRateDoh) Then
         mLock.UnlockUI
         mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      Call FillEquipInfo_RentRate
   End If
   
   If Not Validate_Date(mskDate(CONST_MSK_CON_EFF_DATE).Text, True, , , False, False) Then
      GoTo BEFORE_EXIT
   End If
   
   Call CalRentTime
   Call OnReCalculateRentTime
   Call OnReCalculateRent
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnMskDateConEffDateChanged")
   Err.Raise gErrhandler.LastErrNo, "OnMskDateConEffDateChanged", gErrhandler.LastErrMsg
End Sub

Private Sub OnReCalculateConEndDate()
Call LockFilling
On Error GoTo ErrHandle
Dim sRentTypeCode As String
Dim dConEffDate As Date
Dim dConEndDate As Date
Dim nMonths As Long
Dim nWeeks As Long
Dim nDays As Long
Dim bValid As Boolean

   sRentTypeCode = GetCboEquipRentTypeCode
   If sRentTypeCode = EQUIP_RENT_TYPE_HOURLY Then
      'Do Nothing
   Else
      bValid = True
      If Not Validate_Date(mskDate(CONST_MSK_CON_EFF_DATE).Text, True, dConEffDate, , False, False) Then
         bValid = False
      End If
      If bValid Then
         Select Case sRentTypeCode
            Case EQUIP_RENT_TYPE_MONTHLY, EQUIP_RENT_TYPE_YEARLY
               nMonths = val(txtEquipRentTime(0).Text)
               nDays = val(txtEquipRentTime(1).Text)
               If nMonths > 0 Or nDays > 0 Then
                  'dConEndDate = AddMonths(dConEffDate, nMonths, nDays)
                   If mskDate(2).Text <> gConstMskDate Then
                     dConEndDate = mskDate(2).Text
                  Else
                     bValid = False
                  End If
               Else
                  bValid = False
               End If
            Case EQUIP_RENT_TYPE_WEEKLY
               nWeeks = val(txtEquipRentTime(0).Text)
               nDays = val(txtEquipRentTime(1).Text)
               If nWeeks > 0 Or nDays > 0 Then
                  'dConEndDate = AddWeeks(dConEffDate, nWeeks, nDays)
                   If mskDate(2).Text <> gConstMskDate Then
                     dConEndDate = mskDate(2).Text
                  Else
                     bValid = False
                  End If
               Else
                  bValid = False
               End If
            Case EQUIP_RENT_TYPE_DAILY
               nDays = val(txtEquipRentTime(0).Text)
               If nDays > 0 Then
                   'dConEndDate = AddDays(dConEffDate, nDays)
                   If mskDate(2).Text <> gConstMskDate Then
                     dConEndDate = mskDate(2).Text
                  Else
                     bValid = False
                  End If
               Else
                  bValid = False
               End If
         End Select
      End If
      If bValid Then
         mskDate(CONST_MSK_CON_END_DATE).Text = ThaiDate(DateToYMD(dConEndDate))
      Else
         mskDate(CONST_MSK_CON_END_DATE).Text = gConstMskDate
      End If
   End If
   
   Call OnReCalculateRentTime
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnReCalculateConEndDate")
   Err.Raise gErrhandler.LastErrNo, "OnReCalculateConEndDate", gErrhandler.LastErrMsg
End Sub

Private Sub OnReCalculateRentTime()
Call LockFilling
On Error GoTo ErrHandle
Dim dConEffDate As Date, sConEffDate As String
Dim dConEndDate As Date, sConEndDate As String
Dim sRentTypeCode As String
Dim sRentTime As String
Dim dRentTime As Double
Dim nMonths As Long
Dim nWeeks As Long
Dim nDays As Long
Dim nHours As Long
Dim bValid As Boolean

   'tEquipInfo_RentTime
   m_tmpEquipInfo.sConEffDate = ""
   m_tmpEquipInfo.sConEndDate = ""
   m_tmpEquipInfo.sRentTime = ""
   m_tmpEquipInfo.dRentTime = 0
   m_tmpEquipInfo.nMonths = 0
   m_tmpEquipInfo.nWeeks = 0
   m_tmpEquipInfo.nDays = 0
   m_tmpEquipInfo.nHours = 0
   
   bValid = True
   
   If Validate_Date(mskDate(CONST_MSK_CON_EFF_DATE).Text, True, dConEffDate, , False, False) Then
      sConEffDate = DateToYMD(dConEffDate)
   End If
   If Validate_Date(mskDate(CONST_MSK_CON_END_DATE).Text, True, dConEndDate, , False, False) Then
      sConEndDate = DateToYMD(dConEndDate)
   End If
   
   sRentTypeCode = GetCboEquipRentTypeCode
   If sRentTypeCode = EQUIP_RENT_TYPE_HOURLY Then
      sRentTime = txtEquipRentTime(0).Text
      If Not (Len(sConEffDate) > 0 And Len(sRentTime) > 0) Then
         bValid = False
      End If
   Else
'      If Not (Len(sConEffDate) > 0 And Len(sConEndDate) > 0 And dConEndDate >= dConEffDate) Then
'         bValid = False
'      End If
      If Not (Len(sConEffDate) > 0 And (Len(sConEndDate) > 0 Or nMonths > 0 Or nDays > 0)) Then
         bValid = False
      End If
   End If
   
   If bValid Then
      Select Case sRentTypeCode
         Case EQUIP_RENT_TYPE_MONTHLY, EQUIP_RENT_TYPE_YEARLY
            'dRentTime = GetMonthsInBetween(dConEffDate, dConEndDate + 1, nMonths, nDays)
            dRentTime = GetMonthsInBetweenFromCalRent(sConEffDate, sConEndDate, nMonths, nDays)
            txtEquipRentTime(0).Text = IIf(nMonths > 0, CStr(nMonths), "")
            txtEquipRentTime(1).Text = IIf(nDays > 0, CStr(nDays), "")
         Case EQUIP_RENT_TYPE_WEEKLY
            dRentTime = GetWeeksInBetween(dConEffDate, dConEndDate + 1, nWeeks, nDays)
            txtEquipRentTime(0).Text = IIf(nWeeks > 0, CStr(nWeeks), "")
            txtEquipRentTime(1).Text = IIf(nDays > 0, CStr(nDays), "")
         Case EQUIP_RENT_TYPE_DAILY
            nDays = GetDaysInBetween(dConEffDate, dConEndDate + 1)
            dRentTime = nDays
            txtEquipRentTime(0).Text = IIf(nDays > 0, CStr(nDays), "")
            txtEquipRentTime(1).Text = ""
         Case EQUIP_RENT_TYPE_HOURLY
            nHours = val(sRentTime)
            dRentTime = nHours
      End Select
      
      m_tmpEquipInfo.sConEffDate = ThaiDate(sConEffDate)
      m_tmpEquipInfo.sConEndDate = ThaiDate(sConEndDate)
      m_tmpEquipInfo.sRentTime = sRentTime
      m_tmpEquipInfo.dRentTime = dRentTime
      m_tmpEquipInfo.nMonths = nMonths
      m_tmpEquipInfo.nWeeks = nWeeks
      m_tmpEquipInfo.nDays = nDays
      m_tmpEquipInfo.nHours = nHours
      m_tmpEquipInfo.dRentTime = dRentTime
   Else
      txtEquipRentTime(0).Text = ""
      txtEquipRentTime(1).Text = ""
   End If
   
   Call OnReCalculateRent
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnReCalculateRentTime")
   Err.Raise gErrhandler.LastErrNo, "OnReCalculateRentTime", gErrhandler.LastErrMsg
End Sub

Private Sub OnReCalculateRent()
Call LockFilling
On Error GoTo ErrHandle
Dim dRentRate As Double
Dim dRentAmt As Double
Dim dDriveAmt As Double
Dim dSumRent As Double

   'tEquipInfo_RentAmt
   m_tmpEquipInfo.sRentAmt = ""
   m_tmpEquipInfo.bDriveFlag = False
   m_tmpEquipInfo.sDriveAmt = ""
   m_tmpEquipInfo.sSumRent = ""
   
   If m_tmpEquipInfo.sRentRate <> "" Then
      dRentRate = val(m_tmpEquipInfo.sRentRate)
      If m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_YEARLY Then dRentRate = dRentRate / 12
   End If
   
   If m_tmpEquipInfo.sRentRate <> "" And m_tmpEquipInfo.dRentTime >= 0 Then
      'Calculate RentAmt
      dRentAmt = dRentRate * m_tmpEquipInfo.dRentTime
      m_tmpEquipInfo.sRentAmt = RoundInt(dRentAmt)
      dRentAmt = val(m_tmpEquipInfo.sRentAmt)
      
      'Calcuate DriveAmt
      If chkEquipDriveFlag.value = vbChecked Then
         m_tmpEquipInfo.bDriveFlag = True
         
         
         If m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_YEARLY Then
            dDriveAmt = val(m_tmpEquipInfo.sDriveRate / 12) * m_tmpEquipInfo.dRentTime
         Else
            dDriveAmt = val(m_tmpEquipInfo.sDriveRate) * m_tmpEquipInfo.dRentTime
         End If
         
         m_tmpEquipInfo.sDriveAmt = RoundInt(dDriveAmt)
         dDriveAmt = val(m_tmpEquipInfo.sDriveAmt)
      End If
      
      'Calcuate SumRent
      dSumRent = dRentAmt + dDriveAmt
      m_tmpEquipInfo.sSumRent = RoundMoney(dSumRent)
      dSumRent = val(m_tmpEquipInfo.sSumRent)
      
      m_tmpEquipInfo.sConEffDate = m_tmpEquipInfo.sConEffDate
      m_tmpEquipInfo.sConEndDate = m_tmpEquipInfo.sConEndDate
   End If
   
   txtEquipRentAmt.Text = FormatMoney(m_tmpEquipInfo.sRentAmt)
   txtEquipDriveAmt.Text = FormatMoney(m_tmpEquipInfo.sDriveAmt)
   txtEquipSumRent.Text = FormatMoney(m_tmpEquipInfo.sSumRent)

BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnReCalculateRent")
   Err.Raise gErrhandler.LastErrNo, "OnReCalculateRent", gErrhandler.LastErrMsg
End Sub

Private Sub OnReCalculateSumAmt()
Call LockFilling
On Error GoTo ErrHandle
Dim dSumRentAmt As Double
Dim dSumDriveAmt As Double
Dim dSumRentDriveAmt As Double
Dim i As Long
   
   If m_EquipRent.nEquip > 0 Then
      For i = 0 To m_EquipRent.nEquip - 1
         dSumRentAmt = dSumRentAmt + val(m_EquipRent.aEquip(i).sRentAmt)
         dSumDriveAmt = dSumDriveAmt + val(m_EquipRent.aEquip(i).sDriveAmt)
         dSumRentDriveAmt = dSumRentDriveAmt + val(m_EquipRent.aEquip(i).sSumRent)
      Next
      m_EquipRent.sRentAmt = RoundMoney(dSumRentAmt)
      m_EquipRent.sDriveAmt = RoundMoney(dSumDriveAmt)
      m_EquipRent.sSumRentDriveAmt = RoundMoney(dSumRentDriveAmt)
   Else
      m_EquipRent.sRentAmt = ""
      m_EquipRent.sDriveAmt = ""
      m_EquipRent.sSumRentDriveAmt = ""
   End If

BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnReCalculateSumAmt")
   Err.Raise gErrhandler.LastErrNo, "OnReCalculateSumAmt", gErrhandler.LastErrMsg
End Sub

Private Function E2_GetEquipRent(ByVal sDocNo As String, ByVal sRentType As String, ByRef pEquipRentInfo As tEquipRentInfo) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pPipeData As clsPipeData
Dim nRowCount As Long
Dim nColCount As Long
Dim i As Long
Dim dConEffDate As Date
Dim dConEndDate As Date
Dim sInternalEffDate As String
Dim sInternalEndDate As String

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TYPE", sRentType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetEquipRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   If Not copyClick Then
      pEquipRentInfo.sRentId = SASDGetValue(gSASc, pSASD_Out, "RENT_ID")
   End If
   pEquipRentInfo.sDocNo = sDocNo
   pEquipRentInfo.sDocDate = SASDGetValue(gSASc, pSASD_Out, "DOC_DATE")
   pEquipRentInfo.sFlagAppr = SASDGetValue(gSASc, pSASD_Out, "FLAG_APPR")
   
   pEquipRentInfo.sRentOrgId = SASDGetValue(gSASc, pSASD_Out, "RENT_ORG_ID")
   pEquipRentInfo.sRentOrgCode = SASDGetValue(gSASc, pSASD_Out, "RENT_ORG_CODE")
   pEquipRentInfo.sRentOrgName = SASDGetValue(gSASc, pSASD_Out, "RENT_ORG_NAME")
   pEquipRentInfo.sRentOrgIdParent = SASDGetValue(gSASc, pSASD_Out, "RENT_ORG_ID_PARENT")
   
   pEquipRentInfo.sRenterID = SASDGetValue(gSASc, pSASD_Out, "RENTER_ID")
   pEquipRentInfo.sRenterType = SASDGetValue(gSASc, pSASD_Out, "RENTER_TYPE")
   pEquipRentInfo.sRenterCode = SASDGetValue(gSASc, pSASD_Out, "RENTER_CODE")
   pEquipRentInfo.sRenterTitleName = SASDGetValue(gSASc, pSASD_Out, "RENTER_TITLE_NAME")
   pEquipRentInfo.sRenterFirstName = SASDGetValue(gSASc, pSASD_Out, "RENTER_FIRST_NAME")
   pEquipRentInfo.sRenterLastName = SASDGetValue(gSASc, pSASD_Out, "RENTER_LAST_NAME")
   
   pEquipRentInfo.sApprOrgName = SASDGetValue(gSASc, pSASD_Out, "APPR_ORG_NAME")
   pEquipRentInfo.sFlagRateDoh = SASDGetValue(gSASc, pSASD_Out, "FLAG_RATE_DOH")
   
   pEquipRentInfo.sRentMoneyType = SASDGetValue(gSASc, pSASD_Out, "RENT_MONEY_TYPE")
   pEquipRentInfo.sRentMoneyName = SASDGetValue(gSASc, pSASD_Out, "RENT_MONEY_NAME")
   pEquipRentInfo.sInstalType = SASDGetValue(gSASc, pSASD_Out, "INSTAL_TYPE")
   pEquipRentInfo.sRentAmt = SASDGetValue(gSASc, pSASD_Out, "RENT_AMT")
   pEquipRentInfo.sDriveAmt = SASDGetValue(gSASc, pSASD_Out, "DRIVE_AMT")
   pEquipRentInfo.sDiscountPercent = SASDGetValue(gSASc, pSASD_Out, "DISCOUNT_PERCENT")
   pEquipRentInfo.sDiscountAmt = SASDGetValue(gSASc, pSASD_Out, "DISCOUNT_AMT")
   pEquipRentInfo.sVatPercent = SASDGetValue(gSASc, pSASD_Out, "VAT_PERCENT")
   pEquipRentInfo.sVatAmt = SASDGetValue(gSASc, pSASD_Out, "VAT_AMT")
   pEquipRentInfo.sNetRentAmt = SASDGetValue(gSASc, pSASD_Out, "NET_RENT_AMT")
   pEquipRentInfo.sBailPercent = SASDGetValue(gSASc, pSASD_Out, "BAIL_PERCENT")
   pEquipRentInfo.sBailAmt = SASDGetValue(gSASc, pSASD_Out, "BAIL_AMT")
   pEquipRentInfo.sSignRenterName = SASDGetValue(gSASc, pSASD_Out, "SIGN_RENTER_NAME")
   pEquipRentInfo.sSignRenterPos = SASDGetValue(gSASc, pSASD_Out, "SIGN_RENTER_POS")
   pEquipRentInfo.sSignRenterDate = SASDGetValue(gSASc, pSASD_Out, "SIGN_RENTER_DATE")
   pEquipRentInfo.sSignLessorName = SASDGetValue(gSASc, pSASD_Out, "SIGN_LESSOR_NAME")
   pEquipRentInfo.sSignLessorPos = SASDGetValue(gSASc, pSASD_Out, "SIGN_LESSOR_POS")
   pEquipRentInfo.sSignLessorDate = SASDGetValue(gSASc, pSASD_Out, "SIGN_LESSOR_DATE")
   pEquipRentInfo.sApprUser = SASDGetValue(gSASc, pSASD_Out, "APPR_USER")
   pEquipRentInfo.sApprDateTime = SASDGetValue(gSASc, pSASD_Out, "APPR_DATETIME")
   pEquipRentInfo.sREMARK = SASDGetValue(gSASc, pSASD_Out, "REMARK")
   pEquipRentInfo.sCreateUser = SASDGetValue(gSASc, pSASD_Out, "CREATE_USER")
   pEquipRentInfo.sCreateDateTime = SASDGetValue(gSASc, pSASD_Out, "CREATE_DATETIME")
   pEquipRentInfo.sUpdateUser = SASDGetValue(gSASc, pSASD_Out, "UPDATE_USER")
   pEquipRentInfo.sUpdateDateTime = SASDGetValue(gSASc, pSASD_Out, "UPDATE_DATETIME")
 
   If Len(pEquipRentInfo.sRentAmt) > 0 Or Len(pEquipRentInfo.sDriveAmt) > 0 Then
      pEquipRentInfo.sSumRentDriveAmt = RoundMoney(val(pEquipRentInfo.sRentAmt) + val(pEquipRentInfo.sDriveAmt))
   End If
   If val(pEquipRentInfo.sDiscountAmt) > 0 Then
      pEquipRentInfo.bDiscountFlag = True
   End If
   If val(pEquipRentInfo.sBailAmt) > 0 Then
      pEquipRentInfo.bBailFlag = True
   End If

Dim sWorkTypeName As String
Dim sRentTypeName As String
   nRowCount = val(SASDGetValue(gSASc, pSASD_Out, "ROW_COUNT"))
   nColCount = val(SASDGetValue(gSASc, pSASD_Out, "COL_COUNT"))
   If nRowCount > 0 Then
      pEquipRentInfo.nEquip = nRowCount
      ReDim pEquipRentInfo.aEquip(0 To nRowCount - 1)
   
      Set pPipeData = New clsPipeData
      If Not pPipeData.init(gSASc, RowPipe, nRowCount, nColCount, pSASD_Out) Then GoTo BEFORE_EXIT
      For i = 0 To nRowCount - 1
         Call pPipeData.SetValue(i, "RECORD")
         With pEquipRentInfo.aEquip(i)

             .sDohId = pPipeData.GetValue(i)
            .sDohNo = pPipeData.GetValue(i)
'            .sConEffDate = ThaiDate(pPipeData.GetValue(i))
'            .sConEndDate = ThaiDate(pPipeData.GetValue(i))
            sInternalEffDate = pPipeData.GetValue(i)
            .sConEffDate = ThaiDate(sInternalEffDate)
            sInternalEndDate = pPipeData.GetValue(i)
            .sConEndDate = ThaiDate(sInternalEndDate)
            
            .sRentTime = pPipeData.GetValue(i)
                
            .sRentRate = pPipeData.GetValue(i)
            .sSumRent = pPipeData.GetValue(i)
            .sWorkTypeCode = pPipeData.GetValue(i)
            .sWorkTypeName = pPipeData.GetValue(i)

            .sUseTypeCode = pPipeData.GetValue(i)
            .sUseTypeName = pPipeData.GetValue(i)
            
            .sTransport = pPipeData.GetValue(i)
            .sRentTypeCode = pPipeData.GetValue(i)
            sRentTypeName = pPipeData.GetValue(i)
            .sWorkOrgId = pPipeData.GetValue(i)
            .sEqTypeCode = pPipeData.GetValue(i)
            .sRentGroupCode = pPipeData.GetValue(i)
            .sRentGroupName = pPipeData.GetValue(i)
            .sWorkOrgCode = pPipeData.GetValue(i)
            .sWorkOrgName = pPipeData.GetValue(i)
            .sOwnOrgId = pPipeData.GetValue(i)
            .sOwnOrgCode = pPipeData.GetValue(i)
            .sOwnOrgName = pPipeData.GetValue(i)
            .sRentAmt = pPipeData.GetValue(i)
            .bDriveFlag = (pPipeData.GetValue(i) = "Y")
            .sDriveRate = pPipeData.GetValue(i)
            .sDriveAmt = pPipeData.GetValue(i)
            .sWorkPlace = pPipeData.GetValue(i)
            .sRateBookType = pPipeData.GetValue(i)

            .sRateBookName = pPipeData.GetValue(i)
            .sRateDocNo = pPipeData.GetValue(i)
            .sMonthRateStep = pPipeData.GetValue(i)
            .sRateStepNo = pPipeData.GetValue(i)
            
            If copyClick Then
               .sConEffDate = ""
               .sConEndDate = ""
               .sRentTime = ""
               .sRentRate = ""
               .sSumRent = ""
               .sRentAmt = ""
               .sDriveRate = ""
               .sDriveAmt = ""
            End If
            'Restore dRentTime,nMonths,nWeeks,nDays,nHours
            If .sRentTypeCode = EQUIP_RENT_TYPE_HOURLY Then
               .nHours = val(.sRentTime)
               .dRentTime = .nHours
            Else
               If Len(.sConEffDate) > 0 And Len(.sConEndDate) > 0 Then
                  dConEffDate = Str2Date(.sConEffDate)
                  dConEndDate = Str2Date(.sConEndDate)
                  Select Case .sRentTypeCode
                     Case EQUIP_RENT_TYPE_MONTHLY, EQUIP_RENT_TYPE_YEARLY
                        '.dRentTime = GetMonthsInBetween(dConEffDate, dConEndDate + 1, .nMonths, .nDays)
                        .dRentTime = GetMonthsInBetweenFromCalRent(sInternalEffDate, sInternalEndDate, .nMonths, .nDays)
                     Case EQUIP_RENT_TYPE_WEEKLY
                        .dRentTime = GetWeeksInBetween(dConEffDate, dConEndDate + 1, .nWeeks, .nDays)
                     Case EQUIP_RENT_TYPE_DAILY
                        .nDays = GetDaysInBetween(dConEffDate, dConEndDate + 1)
                        .dRentTime = .nDays
                  End Select
               End If
            End If
            
         End With
      Next
   Else
      Erase pEquipRentInfo.aEquip
      pEquipRentInfo.nEquip = 0
   End If

   E2_GetEquipRent = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetEquipRent")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_InsEquipRent(ByRef pEquipRentInfo As tEquipRentInfo, ByVal sRentType As String) As Boolean
On Error GoTo ErrHandle
Dim sServiceOption As String
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim i As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Len(pEquipRentInfo.sRentId) = 0 Then
      sServiceOption = SERVICE_OPTION_INSERT
   Else
      sServiceOption = SERVICE_OPTION_UPDATE
   End If
   
   If Not SASDAddVar(gSASc, pSASD_In, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_ID", pEquipRentInfo.sRentId) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID_PARENT", gUser.Parent_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_TASK", gUser.ORG_TASK) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "DOC_NO", pEquipRentInfo.sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "DOC_DATE", pEquipRentInfo.sDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "FLAG_FOR_DOH_ORG", pEquipRentInfo.sFlagForDohOrg) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "FLAG_CONSIGN", pEquipRentInfo.sFlagConsign) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "FLAG_APPR", pEquipRentInfo.sFlagAppr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_ORG_ID", pEquipRentInfo.sRentOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TYPE", sRentType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENTER_ID", pEquipRentInfo.sRenterID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_MONEY_TYPE", pEquipRentInfo.sRentMoneyType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_MONEY_NAME", pEquipRentInfo.sRentMoneyName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "INSTAL_TYPE", pEquipRentInfo.sInstalType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "DISCOUNT_FLAG", IIf(pEquipRentInfo.bDiscountFlag, "Y", "N")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "DISCOUNT_PERCENT", pEquipRentInfo.sDiscountPercent) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "DISCOUNT_AMT", pEquipRentInfo.sDiscountAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BAIL_FLAG", IIf(pEquipRentInfo.bBailFlag, "Y", "N")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BAIL_AMT", pEquipRentInfo.sBailAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_RENTER_NAME", pEquipRentInfo.sSignRenterName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_RENTER_POS", pEquipRentInfo.sSignRenterPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_RENTER_DATE", pEquipRentInfo.sSignRenterDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_LESSOR_NAME", pEquipRentInfo.sSignLessorName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_LESSOR_POS", pEquipRentInfo.sSignLessorPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_LESSOR_DATE", pEquipRentInfo.sSignLessorDate) Then GoTo BEFORE_EXIT
   
   For i = 0 To pEquipRentInfo.nEquip - 1
      If Not SASDAddVar_Array(gSASc, pSASD_In, "SEQ_NUM", CStr(i + 1), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DOH_ID", pEquipRentInfo.aEquip(i).sDohId, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DOH_NO", pEquipRentInfo.aEquip(i).sDohNo, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "CON_EFF_DATE", DateDMY2YMD(pEquipRentInfo.aEquip(i).sConEffDate), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "CON_END_DATE", DateDMY2YMD(pEquipRentInfo.aEquip(i).sConEndDate), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "SUM_RENT", pEquipRentInfo.aEquip(i).sSumRent, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "WORK_ORG_ID", pEquipRentInfo.aEquip(i).sWorkOrgId, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "WORK_PLACE", pEquipRentInfo.aEquip(i).sWorkPlace, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "TRANSPORT", pEquipRentInfo.aEquip(i).sTransport, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "WORK_TYPE_CODE", "M", i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "USE_TYPE_CODE", pEquipRentInfo.aEquip(i).sUseTypeCode, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_TYPE_CODE", pEquipRentInfo.aEquip(i).sRentTypeCode, i) Then GoTo BEFORE_EXIT
      Select Case pEquipRentInfo.aEquip(i).sRentTypeCode
         Case EQUIP_RENT_TYPE_MONTHLY, EQUIP_RENT_TYPE_YEARLY
            If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_TIME", CStr(pEquipRentInfo.aEquip(i).dRentTime), i) Then GoTo BEFORE_EXIT
         Case EQUIP_RENT_TYPE_WEEKLY
            If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_TIME", CStr(pEquipRentInfo.aEquip(i).nWeeks), i) Then GoTo BEFORE_EXIT
         Case EQUIP_RENT_TYPE_DAILY
            If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_TIME", CStr(pEquipRentInfo.aEquip(i).nDays), i) Then GoTo BEFORE_EXIT
         Case EQUIP_RENT_TYPE_HOURLY
            If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_TIME", pEquipRentInfo.aEquip(i).sRentTime, i) Then GoTo BEFORE_EXIT
      End Select
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_RATE", pEquipRentInfo.aEquip(i).sRentRate, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_AMT", pEquipRentInfo.aEquip(i).sRentAmt, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DRIVE_FLAG", IIf(pEquipRentInfo.aEquip(i).bDriveFlag, "Y", "N"), i) Then GoTo BEFORE_EXIT
      'If Not SASDAddVar_Array(gSASc, pSASD_In, "DRIVE_RATE", pEquipRentInfo.aEquip(i).sDriveRate, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DRIVE_RATE", IIf(pEquipRentInfo.aEquip(i).bDriveFlag, pEquipRentInfo.aEquip(i).sDriveRate, "0.00"), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DRIVE_AMT", pEquipRentInfo.aEquip(i).sDriveAmt, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RATE_BOOK_TYPE", pEquipRentInfo.aEquip(i).sRateBookType, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RATE_AGE", "", i) Then GoTo BEFORE_EXIT
   Next
   If Not SASDAddVar(gSASc, pSASD_In, "ROWS", CStr(pEquipRentInfo.nEquip)) Then GoTo BEFORE_EXIT
   
   If sServiceOption = SERVICE_OPTION_INSERT Then
      If Not CallService(gSASc, "E2_InsEquipRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
      Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
      pEquipRentInfo.sRentId = SASDGetValue(gSASc, pSASD_Out, "RENT_ID")
   Else
      If Not CallService(gSASc, "E2_InsEquipRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
      Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   End If

   E2_InsEquipRent = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_InsEquipRent")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_DelEquipRent(ByVal sRentId As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pMsgUpdateCalRent As String

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_ID", sRentId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_DelEquipRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   pMsgUpdateCalRent = gSASc.SASDGetValue(pSASD_Out, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   If Not SASDShow_Return_Delete(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)

   E2_DelEquipRent = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_DelEquipRent")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_ApprEquipRent(ByVal sRentId As String, ByVal sFlagAppr As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim rcode As Integer
Dim RowCount As Integer
Dim DOHNO As String
Dim oldDohNo As String
Dim pMsg As String
Dim out_EC1_DOH_NO As String
Dim out_EC1_DOC_DATE As String
Dim idx_EC1_DOH_NO As Long
Dim idx_EC1_DOC_DATE As Long
Dim blnEOF As Boolean
Dim i As Integer
Dim pMsgUpdateCalRent As String

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_ID", sRentId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "FLAG_APPR", sFlagAppr) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_ApprEquipRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   rcode = val(gSASc.SASDGetValue(pSASD_Out, "RET_CODE"))
   RowCount = val(gSASc.SASDGetValue(pSASD_Out, "ROW_COUNT"))
   If rcode = RET_INVALID_PRECONDITION And RowCount > 0 Then
      'ไม่สามารถยืนยันได้ เนื่องจากมี EC1 ที่ Stamp RENT_ID ไม่ตรงกับช่วงที่เช่าอยู่
      out_EC1_DOH_NO = gSASc.SASDGetValue(pSASD_Out, "EC1_DOH_NO")
      out_EC1_DOC_DATE = gSASc.SASDGetValue(pSASD_Out, "EC1_DOC_DATE")
      idx_EC1_DOH_NO = 1
      idx_EC1_DOC_DATE = 1
   
      For i = 0 To RowCount - 1
         DOHNO = Format_Machine(Trim$(GetParam(out_EC1_DOH_NO, idx_EC1_DOH_NO, blnEOF)))
         If DOHNO <> oldDohNo Then
            pMsg = pMsg & IIf(pMsg = "", "", vbCrLf) & "เครื่องจักรกล : " & DOHNO & vbCrLf
            pMsg = pMsg & "วันที่ : " & Trim$(GetParam(out_EC1_DOC_DATE, idx_EC1_DOC_DATE, blnEOF))
            oldDohNo = DOHNO
         Else
            pMsg = pMsg & ", " & Trim$(GetParam(out_EC1_DOC_DATE, idx_EC1_DOC_DATE, blnEOF))
         End If
      Next i
      If Len(pMsg) > 0 Then
         pMsg = "ไม่สามารถยืนยันการขอใช้ได้ เนื่องจาก พบ EC1 ที่บันทึกไม่ตรงกับช่วงวันที่ขอใช้ ต้องทำการลบ EC1 ออกก่อน ดังนี้ " & vbCrLf & pMsg
         Call MsgBox(pMsg, vbExclamation, MSG_TITLE_EXCLAMATION, , , True)
      End If
   Else
      pMsgUpdateCalRent = gSASc.SASDGetValue(pSASD_Out, "UPDATE_CAL_RENT")
      If pMsgUpdateCalRent <> "" Then
         Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
      End If

      If Not SASDShow_Return_Update(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
      'Call Message Show Add Data Complete
      Call GetResMsg(0, GetMsg(Run_Data_Ready, cmdAct(5).Caption), , vbInformation, MSG_TITLE_INFORMATION)
   End If
   
   E2_ApprEquipRent = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_ApprEquipRent")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_CancelApprRent(ByVal sRentId As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_ID", sRentId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_CancelApprRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   Call GetResMsg(0, GetMsg(Run_Data_Ready, cmdAct(6).Caption), , vbInformation, MSG_TITLE_INFORMATION)

   E2_CancelApprRent = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_CancelApprRent")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_GetEquip(ByVal sDohNo As String, ByRef pEquipInfo As tEquipInfo) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "DOH_NO", Replace$(sDohNo, "-", "")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetEquip", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   pEquipInfo.sDohId = SASDGetValue(gSASc, pSASD_Out, "DOH_ID")
   pEquipInfo.sDohNo = SASDGetValue(gSASc, pSASD_Out, "DOH_NO")
   pEquipInfo.sEqDohNo = SASDGetValue(gSASc, pSASD_Out, "EQ_DOH_NO")
   pEquipInfo.sEqTypeCode = SASDGetValue(gSASc, pSASD_Out, "EQ_TYPE_CODE")
   pEquipInfo.sRentGroupCode = SASDGetValue(gSASc, pSASD_Out, "RENT_GROUP_CODE")
   pEquipInfo.sRentGroupName = SASDGetValue(gSASc, pSASD_Out, "RENT_GROUP_NAME")
   pEquipInfo.sOwnOrgId = SASDGetValue(gSASc, pSASD_Out, "OWNER_ORG_ID")
   pEquipInfo.sOwnOrgCode = SASDGetValue(gSASc, pSASD_Out, "OWNER_ORG_CODE")
   pEquipInfo.sOwnOrgName = SASDGetValue(gSASc, pSASD_Out, "OWNER_ORG_NAME")
   pEquipInfo.sDisposalFlag = SASDGetValue(gSASc, pSASD_Out, "DISPOSAL_FLAG")
   
   E2_GetEquip = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetEquip")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_GetCurrRentRate(ByRef pEquipInfo As tEquipInfo, ByVal sConEffDate As String, ByVal sRentTypeCode As String, ByVal sFlagRateDoh As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pCode As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "DOH_ID", pEquipInfo.sDohId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "CON_EFF_DATE", sConEffDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TYPE_CODE", sRentTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "FLAG_RATE_DOH", sFlagRateDoh) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetCurrRentRate", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out, pCode, , False) Then
      If pCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If pCode = RET_OK Then
      pEquipInfo.sDriveRate = SASDGetValue(gSASc, pSASD_Out, "DRIVE_RATE")
      pEquipInfo.sRateBookType = SASDGetValue(gSASc, pSASD_Out, "RATE_BOOK_TYPE")
      pEquipInfo.sRateBookName = SASDGetValue(gSASc, pSASD_Out, "RATE_BOOK_NAME")
      pEquipInfo.sRentRate = SASDGetValue(gSASc, pSASD_Out, "RENT_RATE")
      pEquipInfo.sRateStepNo = SASDGetValue(gSASc, pSASD_Out, "STEP_NO")
      
      pEquipInfo.sRateDocNo = SASDGetValue(gSASc, pSASD_Out, "RATE_DOC_NO")
      pEquipInfo.sMonthRateStep = SASDGetValue(gSASc, pSASD_Out, "MONTH_RATE_STEP")
      
     
                       
   End If
   
   E2_GetCurrRentRate = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetCurrRentRate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_GetPersonEquipRent(ByVal sRentType As String, ByRef sSignRenterName As String, ByRef sSignRenterPos As String, ByRef sSignLessorName As String, ByRef sSignLessorPos As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   sSignRenterName = ""
   sSignRenterPos = ""
   sSignLessorName = ""
   sSignLessorPos = ""

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TYPE", sRentType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_GetPersonEquipRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   sSignRenterName = SASDGetValue(gSASc, pSASD_Out, "SIGN_RENTER_NAME")
   sSignRenterPos = SASDGetValue(gSASc, pSASD_Out, "SIGN_RENTER_POS")
   sSignLessorName = SASDGetValue(gSASc, pSASD_Out, "SIGN_LESSOR_NAME")
   sSignLessorPos = SASDGetValue(gSASc, pSASD_Out, "SIGN_LESSOR_POS")
   
   E2_GetPersonEquipRent = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetPersonEquipRent")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function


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

Private Sub mskEquipWorkOrg_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskEquipWorkOrg)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipWorkOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
If IsFilling Then Exit Sub
On Error GoTo ErrHandle
   
   If mMode = Initial Then
      If Len(m_EquipRent.sRentId) > 0 Then
         Call ClearEquipRent(bClearDocNo:=False)
         Call SetMode(Initial)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub
If mMode <> Initial Then Exit Sub
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not CheckKeyPress_Permission(cmdDocNo.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
Dim pEquipRent As tEquipRentInfo
Dim sDocNo As String

   sDocNo = Trim$(txtDocNo.Text)
   If Len(sDocNo) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not E2_GetEquipRent(sDocNo, RENT_TYPE_M, pEquipRent) Then
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call FillEquipRent(pEquipRent, bFillDocNo:=False)
   Call SetMode(Initial)
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub OnCmdDocNoClick()
On Error GoTo ErrHandle
Dim frm As frmEMSS234
Dim sDocNo As String

   Set frm = New frmEMSS234
   frm.FlagFixUserOrg = True
   frm.RENT_TYPE = RENT_TYPE_M
   frm.show vbModal
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   sDocNo = frm.gDOC_NO
      
Dim pEquipRent As tEquipRentInfo
   If Not E2_GetEquipRent(sDocNo, RENT_TYPE_M, pEquipRent) Then
      GoTo BEFORE_EXIT
   End If
     
   Call FillEquipRent(pEquipRent, bFillDocNo:=True)
   
   If copyClick Then
      Call SetMode(mMode)
   Else
      Call SetMode(Initial)
   End If
   
   mLock.UnlockUI
   txtDocNo.SetFocus
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub
Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call OnCmdDocNoClick
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub OnGrdEquipRowChanged()
Dim k As Long
   If grdEquip.row > 0 Then
      k = grdEquip.RowIndex(grdEquip.row) - 1
      Call FillEquipInfo(m_EquipRent.aEquip(k))
   Else
      Call ClearEquipInfo
   End If
   Call SetSubMode(Initial)
End Sub
Private Sub grdEquip_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
If IsFilling Then Exit Sub
On Error GoTo ErrHandle
   OnGrdEquipRowChanged
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdEquip_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDetail_Click(Index As Integer)
On Error GoTo ErrHandle
Dim i As Long

   fraTab(Index).Visible = True
   For i = 0 To 1
      If Index <> i Then
         fraTab(i).Visible = False
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sDateOld As String
Dim sDateNew As String

   sDateOld = mskDate(Index).Text
   Call ClickCalendar(mskDate(Index))
   sDateNew = mskDate(Index).Text
   If sDateOld = sDateNew Then
      'Unchange
      GoTo BEFORE_EXIT
   End If

   Select Case Index
      Case CONST_MSK_CON_EFF_DATE
         Call OnMskDateConEffDateChanged(bValidate:=False)
      Case CONST_MSK_CON_END_DATE
         Call OnMskDateConEffDateChanged
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDate(Index).SetFocus
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub mskDate_Change(Index As Integer)
If IsFilling Then Exit Sub
On Error GoTo ErrHandle

'   Select Case Index
'      Case CONST_MSK_CON_EFF_DATE
'         Call ClearEquipInfo_RentRate
'         m_bFlagChange = True
'      Case CONST_MSK_CON_END_DATE
'         m_bFlagChange = True
'   End Select
   Select Case Index
      Case CONST_MSK_CON_EFF_DATE
         Call ClearEquipInfo_RentRate
         m_bFlagChange = True
         
      Case CONST_MSK_CON_END_DATE
         m_bFlagChange = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_KeyPress(Index As Integer, KeyAscii As Integer)
'If KeyAscii <> 13 Then Exit Sub
'On Error GoTo ErrHandle
'   If Not mLock.lockUI Then
'      Exit Sub
'   End If
'
'   If (Index = CONST_MSK_CON_EFF_DATE Or Index = CONST_MSK_CON_END_DATE) And txtEquipRentTime(0).tag <> "H" Then
'      txtEquipRentTime(0).Text = "0"
'      txtEquipRentTime(1).Text = "0"
'   End If
'
'   Select Case Index
'      Case CONST_MSK_CON_EFF_DATE
'         Call OnMskDateConEffDateChanged
'
'      Case CONST_MSK_CON_END_DATE
'         Call OnMskDateConEffDateChanged(bValidate:=False)
'   End Select

If KeyAscii <> 13 Then Exit Sub
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   If (Index = CONST_MSK_CON_EFF_DATE Or Index = CONST_MSK_CON_END_DATE) And txtEquipRentTime(0).tag <> "H" Then
      txtEquipRentTime(0).Text = "0"
      txtEquipRentTime(1).Text = "0"
   End If

   Select Case Index
      Case CONST_MSK_CON_EFF_DATE
         'Call CalRentTime
         Call OnMskDateConEffDateChanged
      Case CONST_MSK_CON_END_DATE
         'Call CalRentTime
         Call OnMskDateConEffDateChanged(bValidate:=False)
         
   End Select

BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub mskDate_LostFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case CONST_MSK_CON_EFF_DATE, CONST_MSK_CON_END_DATE
         'Call CalRentTime
         'Call OnMskDateConEffDateChanged(bValidate:=False)
   End Select

BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdEquipDohNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim frm As frmEMSS246_1
Dim sDohNo As String

   Set frm = New frmEMSS246_1
   frm.mSERVICE_OPTION = "2"
   frm.mOTHER_DOH_OPTION = "N"
   Load frm
   frm.show vbModal
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   sDohNo = Trim$(frm.DOH_NO)
   If Len(sDohNo) = 0 Then GoTo BEFORE_EXIT
   
   mskEquipDohNo.Text = sDohNo
   Call OnMskEquipDohNoChanged(bValidate:=False)
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frm Is Nothing Then
      Unload frm
      Set frm = Nothing
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub OnMskEquipDohNoChanged(Optional ByVal bValidate As Boolean = True)
Call LockFilling
On Error GoTo ErrHandle
Dim sDohNo As String

   Call ClearEquipInfo_DohNo

   If bValidate Then
      If Not Validate_MskMachine(mskEquipDohNo, True) Then
         mLock.UnlockUI
         mskEquipDohNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   sDohNo = mskEquipDohNo.Text
   If InStr(sDohNo, "_") > 0 Then GoTo BEFORE_EXIT
   If Not E2_GetEquip(sDohNo, m_tmpEquipInfo) Then
      mLock.UnlockUI
      mskEquipDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If m_tmpEquipInfo.sDisposalFlag = "Y" Then
      Call GetResMsg(0, "เครื่องจักรกลหมายเลข " & mskEquipDohNo.Text & " มีการบันทึกประกาศขายทอดตลาดแล้ว ไม่สามารถขอใช้ได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskEquipDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call FillEquipInfo_DohNo
   
   Call OnMskDateConEffDateChanged(bValidate:=False)

BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnMskEquipDohNoChanged")
   Err.Raise gErrhandler.LastErrNo, "OnMskEquipDohNoChanged", gErrhandler.LastErrMsg
End Sub
Private Sub mskEquipDohNo_Change()
If IsFilling Then Exit Sub
On Error GoTo ErrHandle

   Call ClearEquipInfo_DohNo

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskEquipDohNo_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnMskEquipDohNoChanged

BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipDohNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub mskEquipWorkOrg_Change()
If IsFilling Then Exit Sub
On Error GoTo ErrHandle

   m_tmpEquipInfo.sWorkOrgId = ""
   m_tmpEquipInfo.sWorkOrgCode = ""
   m_tmpEquipInfo.sWorkOrgName = ""
   txtEquipWorkOrgName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipWorkOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskEquipWorkOrg_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub
Call LockFilling
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim pOrgID As String
Dim pOrgCode As String
Dim pOrgSubCode As String
Dim pOrgName As String
   
   If Not Validate_Org(mskEquipWorkOrg, , lblEquipWorkOrg.Caption) Then
      mLock.UnlockUI
      mskEquipWorkOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not modLookup.GetOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskEquipWorkOrg) Then
      mLock.UnlockUI
      mskEquipWorkOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   m_tmpEquipInfo.sWorkOrgId = pOrgID
   m_tmpEquipInfo.sWorkOrgCode = pOrgCode & pOrgSubCode
   m_tmpEquipInfo.sWorkOrgName = pOrgName
   mskEquipWorkOrg.Text = Format_Org(m_tmpEquipInfo.sWorkOrgCode)
   txtEquipWorkOrgName.Text = m_tmpEquipInfo.sWorkOrgName

BEFORE_EXIT:
   On Error Resume Next
   Call UnLockFilling
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipWorkOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub
Private Sub cmdEquipWorkOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim frm As frmEMSS229

   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      On Error Resume Next
      Call LockFilling
      m_tmpEquipInfo.sWorkOrgId = frm.gORG_ID
      m_tmpEquipInfo.sWorkOrgCode = frm.gORG_CODE & frm.gORG_SUBCODE
      m_tmpEquipInfo.sWorkOrgName = frm.gORG_NAME
      mskEquipWorkOrg.Text = Format_Org(m_tmpEquipInfo.sWorkOrgCode)
      txtEquipWorkOrgName.Text = m_tmpEquipInfo.sWorkOrgName
      Call UnLockFilling
      On Error GoTo ErrHandle
   End If
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frm Is Nothing Then
      Unload frm
      Set frm = Nothing
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cboEquipRentType_Click()
On Error GoTo ErrHandle
Dim bLockUI As Boolean
Dim sRentTypeCode As String
   
   sRentTypeCode = GetCboEquipRentTypeCode
   Select Case sRentTypeCode
      Case EQUIP_RENT_TYPE_MONTHLY, EQUIP_RENT_TYPE_YEARLY
         txtEquipRentTime(0).tag = "M"
         txtEquipRentTime(1).tag = "D"
         lblEquipRentTime(1).Caption = "เดือน"
         lblEquipRentTime(2).Caption = "วัน"
      Case EQUIP_RENT_TYPE_WEEKLY
         txtEquipRentTime(0).tag = "W"
         txtEquipRentTime(1).tag = "D"
         lblEquipRentTime(1).Caption = "สัปดาห์"
         lblEquipRentTime(2).Caption = "วัน"
      Case EQUIP_RENT_TYPE_DAILY
         txtEquipRentTime(0).tag = "D"
         txtEquipRentTime(1).tag = ""
         lblEquipRentTime(1).Caption = "วัน"
         lblEquipRentTime(2).Caption = ""
      Case EQUIP_RENT_TYPE_HOURLY
         txtEquipRentTime(0).tag = "H"
         txtEquipRentTime(1).tag = ""
         lblEquipRentTime(1).Caption = "ชั่วโมง"
         lblEquipRentTime(2).Caption = ""
      Case Else
         txtEquipRentTime(0).tag = ""
         txtEquipRentTime(1).tag = ""
         lblEquipRentTime(1).Caption = ""
         lblEquipRentTime(2).Caption = ""
   End Select
   
   If IsFilling Then GoTo BEFORE_EXIT
   
   Select Case mSubMode
      Case Enum_ScrMode.Add, Enum_ScrMode.edit
         EnabledControl txtEquipRentTime(0), (Len(txtEquipRentTime(0).tag) > 0)
         EnabledControl txtEquipRentTime(1), (Len(txtEquipRentTime(1).tag) > 0)
   End Select
   
   If m_tmpEquipInfo.sRentTypeCode <> sRentTypeCode Then
      m_tmpEquipInfo.sRentTypeCode = sRentTypeCode
      
      Select Case sRentTypeCode
         Case EQUIP_RENT_TYPE_HOURLY
            txtEquipRentTime(0).Text = ""
            txtEquipRentTime(1).Text = ""
      End Select
      
      If Not mLock.LockUI Then GoTo BEFORE_EXIT
      bLockUI = True
      Call OnMskDateConEffDateChanged(bValidate:=False)
   End If

BEFORE_EXIT:
   On Error Resume Next
   If bLockUI Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipRentType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub txtEquipRentTime_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_bFlagChange = False
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If txtEquipRentTime(0).tag <> "H" Then
      mskDate(CONST_MSK_CON_END_DATE).Text = ClearMskEd(mskDate(CONST_MSK_CON_END_DATE))
   End If
   Call CalRentTime
   Call OnCalCurrentRentFormRentTime
   Call OnReCalculateRentTime
   Call OnReCalculateRent

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEquipRentTime_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub OnCalCurrentRentFormRentTime()
On Error GoTo ErrHandle

Dim sConEffDate As String
Dim sRentTypeCode As String
Dim sRenterTypeCode As String
Dim sFlagRateDoh As String

   sConEffDate = DateDMY2YMD(mskDate(CONST_MSK_CON_EFF_DATE).Text)
   sRentTypeCode = GetCboEquipRentTypeCode
   sFlagRateDoh = GetFlagRateDoh
   If Len(m_tmpEquipInfo.sDohId) And Len(sConEffDate) > 0 And Len(sConEffDate) > 0 And Len(sFlagRateDoh) > 0 Then
      If Not E2_GetCurrRentRate(m_tmpEquipInfo, sConEffDate, sRentTypeCode, sFlagRateDoh) Then
         mLock.UnlockUI
         mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      Call FillEquipInfo_RentRate
   End If

   Call OnReCalculateConEndDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCalCurrentRentFormRentTime")
   Err.Raise gErrhandler.LastErrNo, "OnCalCurrentRentFormRentTime", gErrhandler.LastErrMsg
End Sub


Private Sub txtEquipRentTime_LostFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'Call OnReCalculateConEndDate
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipRentType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub chkEquipDriveFlag_Click()
If IsFilling Then Exit Sub
On Error GoTo ErrHandle
Dim s As String
   
   'Call OnReCalculateRent
   
   If val(chkEquipDriveFlag) <> 0 Then
      Call OnCalCurrentRentFormRentTime
   Else
      txtEquipDriveRate.Text = ""
      txtEquipDriveAmt.Text = ""
      Call OnReCalculateRent
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkEquipDriveFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkApprFlag_Click(Index As Integer)
If IsFilling Then Exit Sub
Call LockFilling
On Error GoTo ErrHandle
Dim k As Long
   
   Select Case Index
      Case 0: k = 1
      Case 1: k = 0
   End Select
   If chkApprFlag(Index).value = vbChecked Then
      chkApprFlag(k).value = vbUnchecked
   Else
      chkApprFlag(k).value = vbChecked
   End If
   
BEFORE_EXIT:
   On Error Resume Next
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkApprFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub






Private Function ValidateFloating(ByVal sText As String, Optional ByRef dOutValue As Double, Optional ByVal bRequired As Boolean = True, Optional ByVal sCaption As String, Optional ByVal bShowMsg As Boolean = True, Optional ByVal nMaxAfterDot As Long = 2, Optional ByVal dMaxValue As Double = 99999999.99, Optional ByVal bAllowZero As Boolean = True) As Boolean
Dim bValid As Boolean
Dim nDot As Long
Dim nBeforeDot As Long
Dim nAfterDot As Long
Dim i As Long
Dim n As Long
Dim stmp As String
   dOutValue = 0
   n = Len(sText)
   If n = 0 Then
      If bRequired Then
         If bShowMsg Then
            Call GetResMsg(0, GetMsg(Missing_Data, sCaption), , vbExclamation, MSG_TITLE_INFORMATION)
         End If
         Exit Function
      End If
   Else
      bValid = True
      For i = 0 To n - 1
         Select Case Mid$(sText, i + 1, 1)
            Case "0" To "9"
               If nDot > 0 Then
                  nAfterDot = nAfterDot + 1
               Else
                  nBeforeDot = nBeforeDot + 1
               End If
            Case "."
               nDot = nDot + 1
            Case Else
               bValid = False
               Exit For
         End Select
      Next
      If bValid Then
         If nDot > 1 Then
            bValid = False
         ElseIf nDot = 1 Then
            If nBeforeDot <= 0 Or nAfterDot <= 0 Then
               bValid = False
            End If
         End If
      End If
      If Not bValid Then
         If bShowMsg Then
            Call GetResMsg(0, GetMsg(Invalid_Data, sCaption), , vbExclamation, MSG_TITLE_INFORMATION)
         End If
         Exit Function
      End If
      If nAfterDot > nMaxAfterDot Then
         If bShowMsg Then
            Call GetResMsg(0, sCaption & " ต้องมีจุดทศนิยมไม่เกิน " & nMaxAfterDot & " ตำแหน่ง", , vbExclamation, MSG_TITLE_INFORMATION)
         End If
         Exit Function
      End If
      dOutValue = val(sText)
      If Not bAllowZero Then
         If dOutValue = 0 Then
            If bShowMsg Then
               Call GetResMsg(0, sCaption & " ต้องมากกว่า 0", , vbExclamation, MSG_TITLE_INFORMATION)
            End If
            Exit Function
         End If
      End If
      If dOutValue > dMaxValue Then
         If bShowMsg Then
            stmp = "#,##0"
            If nMaxAfterDot > 0 Then
               stmp = stmp & "." & String(nMaxAfterDot, "0")
            End If
            Call GetResMsg(0, sCaption & " ต้องไม่เกินจำนวนไม่เกิน " & Format$(dMaxValue, stmp), , vbExclamation, MSG_TITLE_INFORMATION)
         End If
         Exit Function
      End If
   End If
   ValidateFloating = True
End Function

Private Sub cmdEquipAct_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim k As Long
Dim i As Long

   Select Case Index
      Case 0   'Copy
          copyClick = True
          
          Call OnCmdDocNoClick
          
          copyClick = False
          If mMode = Add Then
            cmdAct(0).Visible = True
            cmdAct(0).Enabled = False
          ElseIf mMode = edit Then
            cmdAct(1).Visible = True
            cmdAct(1).Enabled = False
          End If
'         Dim pCopyEquip As tEquipInfo
'         pCopyEquip = m_tmpEquipInfo
'         pCopyEquip.sConEffDate = ""
'         pCopyEquip.sConEndDate = ""
'         pCopyEquip.sTransport = ""
'         Call FillEquipInfo(pCopyEquip)
'         Call SetSubMode(Add)
'         Call OnMskDateConEffDateChanged(bValidate:=False)
'         mLock.UnlockUI
'         mskEquipDohNo.SetFocus
         
      Case 1   'Add
         grdEquip.row = grdEquip.ItemCount
         Call ClearEquipInfo(pMode:=Add)
         Call SetSubMode(Add)
         Call SetCboEquipRentTypeCode(EQUIP_RENT_TYPE_YEARLY)
         mLock.UnlockUI
         mskEquipDohNo.SetFocus
         
      Case 2   'Edit
         Call SetSubMode(edit)
         mLock.UnlockUI
         mskEquipDohNo.SetFocus
      
      Case 3   'Delete
         If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
            GoTo BEFORE_EXIT
         End If
         k = grdEquip.RowIndex(grdEquip.row)
         If k >= 0 Then
            For i = k To m_EquipRent.nEquip - 1
               m_EquipRent.aEquip(i - 1) = m_EquipRent.aEquip(i)
            Next
            m_EquipRent.nEquip = m_EquipRent.nEquip - 1
            If m_EquipRent.nEquip > 0 Then
               ReDim Preserve m_EquipRent.aEquip(0 To m_EquipRent.nEquip - 1)
            Else
               Erase m_EquipRent.aEquip
            End If
            
            On Error Resume Next
            Call LockFilling
            Call m_arrEquip.Remove(k)
            Call m_grdEquip.Rebind
            Call grdEquip.MoveToRowIndex(k)
            Call OnReCalculateSumAmt
            Call UnLockFilling
            On Error GoTo ErrHandle
            Call OnGrdEquipRowChanged
         End If

   End Select

BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Function OnCmdEquipSaveClick() As Boolean
On Error GoTo ErrHandle
Dim sRentTypeCode As String
Dim sUseTypeCode As String
Dim sWorkTypeCode As String
Dim dConEffDate As Date
Dim dConEndDate As Date
Dim nMonths As Long
Dim nWeeks As Long
Dim nDays As Long
Dim nHours As Long
Dim k As Long

   If Not Validate_MskMachine(mskEquipDohNo, True, lblEquipDohNo.Caption) Then
      mLock.UnlockUI
      If mskEquipDohNo.Enabled Then mskEquipDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(m_tmpEquipInfo.sDohId) = 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblEquipDohNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskEquipDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sRentTypeCode = GetCboEquipRentTypeCode
   If Len(sRentTypeCode) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEquipRentType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboEquipRentType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_MSK_CON_EFF_DATE).Text, True, dConEffDate, lblDate(CONST_MSK_CON_EFF_DATE), , False) Then
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CONST_MSK_CON_END_DATE).Text, True, dConEndDate, lblDate(CONST_MSK_CON_END_DATE), , False) Then
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   If dConEffDate > dConEndDate Then
      Call GetResMsg(0, lblDate(CONST_MSK_CON_END_DATE).Caption & " ต้องมากกว่าหรือเท่ากับ " & lblDate(CONST_MSK_CON_EFF_DATE).Caption, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sUseTypeCode = GetCboEquipUseTypeCode
   If Len(sUseTypeCode) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEquipUseType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboEquipUseType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtEquipRentTime(0).Text) = 0 And Len(txtEquipRentTime(1).Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEquipRentTime(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If Len(txtEquipRentTime(0).tag) > 0 Then
         txtEquipRentTime(0).SetFocus
      ElseIf Len(txtEquipRentTime(1).tag) > 0 Then
         txtEquipRentTime(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CONST_MSK_DOC_DATE).Text <> gConstMskDate Then
      If Not ValidateDateFromTo(mskDate(CONST_MSK_DOC_DATE).Text, mskDate(CONST_MSK_CON_EFF_DATE).Text, _
            lblDate(CONST_MSK_DOC_DATE).Caption, lblDate(CONST_MSK_CON_EFF_DATE).Caption, False) Then
         mLock.UnlockUI
         mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Select Case txtEquipRentTime(0).tag
      Case "M", "A": nMonths = val(txtEquipRentTime(0).Text)
                nDays = val(txtEquipRentTime(1).Text)
      Case "W": nWeeks = val(txtEquipRentTime(0).Text)
                nDays = val(txtEquipRentTime(1).Text)
      Case "D": nDays = val(txtEquipRentTime(0).Text)
      Case "H": nHours = val(txtEquipRentTime(0).Text)
   End Select
   
   
   Select Case sRentTypeCode
      Case EQUIP_RENT_TYPE_YEARLY
         If nMonths < 12 Then
            Call GetResMsg(0, "ระยะเวลาเช่าต้องไม่ต่ำกว่า 12 เดือน", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEquipRentTime(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      
      Case EQUIP_RENT_TYPE_MONTHLY
         If nMonths < 1 Then
            Call GetResMsg(0, "ระยะเวลาเช่าต้องไม่ต่ำกว่า 1 เดือน", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEquipRentTime(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      Case EQUIP_RENT_TYPE_WEEKLY
         If nWeeks < 1 Then
            Call GetResMsg(0, "ระยะเวลาเช่าต้องไม่ต่ำกว่า 1 สัปดาห์", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEquipRentTime(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      Case EQUIP_RENT_TYPE_DAILY
         If nDays < 1 Then
            Call GetResMsg(0, "ระยะเวลาเช่าต้องไม่ต่ำกว่า 1 วัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEquipRentTime(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      Case EQUIP_RENT_TYPE_HOURLY
         If nHours < 1 Then
            Call GetResMsg(0, "ระยะเวลาเช่าต้องไม่ต่ำกว่า 1 ชั่วโมง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEquipRentTime(0).SetFocus
            GoTo BEFORE_EXIT
         End If
   End Select
   
   Call OnMskDateConEffDateChanged
   
   If Len(m_tmpEquipInfo.sRentRate) = 0 Then
      Call GetResMsg(0, "ไม่พบข้อมูลอัตราค่าเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskEquipDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   
   If txtEquipSumRent.Text = "" Then Call OnReCalculateRent
   
   If Len(m_tmpEquipInfo.sWorkOrgId) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEquipWorkOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskEquipWorkOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   sWorkTypeCode = m_tmpEquipInfo.sWorkTypeCode
   m_tmpEquipInfo.sConEffDate = mskDate(1).Text
   m_tmpEquipInfo.sConEndDate = mskDate(2).Text
   m_tmpEquipInfo.sTransport = txtEquipTransport.Text
   
   m_tmpEquipInfo.sRentTypeCode = sRentTypeCode
   m_tmpEquipInfo.sWorkTypeCode = ""
   m_tmpEquipInfo.sUseTypeCode = sUseTypeCode
   m_tmpEquipInfo.sUseTypeName = ""
   m_tmpEquipInfo.nHours = nHours
   m_tmpEquipInfo.nMonths = nMonths
   m_tmpEquipInfo.nWeeks = nWeeks
   m_tmpEquipInfo.nDays = nDays
   
   If mSubMode = Add Then
      m_EquipRent.nEquip = m_EquipRent.nEquip + 1
      ReDim Preserve m_EquipRent.aEquip(0 To m_EquipRent.nEquip - 1)
      m_EquipRent.aEquip(m_EquipRent.nEquip - 1) = m_tmpEquipInfo
      Call AddGrdEquip(m_tmpEquipInfo)
      
      On Error Resume Next
      Call LockFilling
      Call RebindGrdEquip
      m_grdEquip.MoveLast
      Call UnLockFilling
      On Error GoTo ErrHandle
      Call OnGrdEquipRowChanged
   ElseIf mSubMode = edit Then
      m_tmpEquipInfo.sWorkTypeCode = sWorkTypeCode
      If grdEquip.row > 0 Then
         k = grdEquip.RowIndex(grdEquip.row) - 1
         m_EquipRent.aEquip(k) = m_tmpEquipInfo
         k = grdEquip.RowIndex(grdEquip.row) - 1
         Call UpdateGrdEquip(k, m_tmpEquipInfo)
         Call m_grdEquip.RefreshRowIndex(k + 1)
         Call OnGrdEquipRowChanged
      End If
   End If
   
   Call OnReCalculateSumAmt
   
   OnCmdEquipSaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdEquipSaveClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdEquipSaveClick", gErrhandler.LastErrMsg
End Function
Private Sub cmdEquipSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call OnCmdEquipSaveClick
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdEquipCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call OnGrdEquipRowChanged
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdEquipRentDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Load frmEMSS201_1
   frmEMSS201_1.mskDohNo.Text = Format_Machine(m_tmpEquipInfo.sDohNo)
   Select Case GetFlagRateDoh
      Case FLAG_RATE_DOH_I: frmEMSS201_1.txtFlagRateDoh.Text = "งานกรมทางหลวง"
      Case FLAG_RATE_DOH_O: frmEMSS201_1.txtFlagRateDoh.Text = "งานนอกกรมทางหลวง"
   End Select
   frmEMSS201_1.txtRateBookName.Text = m_tmpEquipInfo.sRateBookName
   frmEMSS201_1.txtRentTypeName.Text = GetEquipRentTypeName(m_tmpEquipInfo.sRentTypeCode)
   frmEMSS201_1.txtRateStepNo.Text = m_tmpEquipInfo.sRateStepNo
   frmEMSS201_1.txtRentRate.Text = FormatMoney(m_tmpEquipInfo.sRentRate)
   frmEMSS201_1.txtRateDocNo.Text = m_tmpEquipInfo.sRateDocNo
   frmEMSS201_1.txtMonthRateStep.Text = m_tmpEquipInfo.sMonthRateStep
   
   If m_tmpEquipInfo.bDriveFlag Then
      frmEMSS201_1.txtDriverRate.Text = FormatMoney(m_tmpEquipInfo.sDriveRate)
   Else
      frmEMSS201_1.txtDriverRate.Text = ""
   End If
   frmEMSS201_1.lblOT.Visible = False
   frmEMSS201_1.txtOTRate.Visible = False
   frmEMSS201_1.lblOTUnit.Visible = False
   
   frmEMSS201_1.show vbModal
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipRentDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub





Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   If flagEMSS250 Then
      Dim frm As frmEMSS250
      Set frm = New frmEMSS250
      frm.FrmMainMenu = fMenu
      Load frm
      Call Openform_Child(frm, , True)
   End If
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0   'Add
         m_oldEquipRent = m_EquipRent
         Call ClearEquipRent(Add, bClearDocNo:=True)
         Call SetMode(Add)
         mLock.UnlockUI
         txtDocNo.SetFocus
         
      Case 1   'Edit
         m_oldEquipRent = m_EquipRent
         Call SetMode(edit)
         
      Case 2   'Delete
         If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
            GoTo BEFORE_EXIT
         End If
         If Not E2_DelEquipRent(m_EquipRent.sRentId) Then
            GoTo BEFORE_EXIT
         End If
         Call ClearEquipRent(bClearDocNo:=True)
         Call SetMode(Initial)
         mLock.UnlockUI
         txtDocNo.SetFocus
         
      Case 3   'Search
         Call OnCmdDocNoClick
      Case 4
         Call OnCmdPrint
      Case 5   'Approve
         Call SetMode(Accept)
      
      Case 6   'Cancel Approv
         If MsgBox("ต้องการยกเลิกยืนยันหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
            GoTo BEFORE_EXIT
         End If
         If Not E2_CancelApprRent(m_EquipRent.sRentId) Then
            GoTo BEFORE_EXIT
         End If
         m_EquipRent.sFlagAppr = FLAG_APPR_O
         m_EquipRent.sApprOrgName = ""
         m_EquipRent.sApprDateTime = ""
         Call FillEquipRent(m_EquipRent, bFillDocNo:=True)
         Call SetMode(Initial)
   End Select
   
   If Index <> 3 And Index <> 4 Then
      cmdAct(Index).Visible = True
      cmdAct(Index).Enabled = False
   End If
   
   If Index <> 2 Then
      txtEquipWorkTypeCode.Text = "M"
      txtEquipWorkTypeName.Text = "งานของผู้ให้เช่า"
   End If
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case mMode
      Case Enum_ScrMode.Add, Enum_ScrMode.edit
         Call FillEquipRent(m_oldEquipRent, bFillDocNo:=True)
         Call SetMode(Initial)
         mLock.UnlockUI
         txtDocNo.SetFocus
      
      Case Enum_ScrMode.Accept
         Call SetMode(Initial)
         chkApprFlag(0).Visible = False
         chkApprFlag(1).Visible = False
         mLock.UnlockUI
         txtDocNo.SetFocus
   End Select

BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   If mMode = Add Or mMode = edit Then
   
      m_EquipRent.sDocNo = Trim$(txtDocNo.Text)
      If Len(m_EquipRent.sDocNo) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Date_MaskEd(mskDate(CONST_MSK_DOC_DATE), lblDate(CONST_MSK_DOC_DATE)) Then
         mLock.UnlockUI
         mskDate(CONST_MSK_DOC_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      m_EquipRent.sDocDate = DateDMY2YMD(mskDate(CONST_MSK_DOC_DATE).Text)
      
      m_EquipRent.sRenterType = ""
      
      If mSubMode <> Initial Then
         stbDetail.Selected(0) = True
         If Not OnCmdEquipSaveClick Then
            GoTo BEFORE_EXIT
         End If
      End If
      If m_EquipRent.nEquip <= 0 Then
         Call GetResMsg(0, "กรุณาระบุรายการเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         stbDetail.Selected(0) = True
         GoTo BEFORE_EXIT
      End If
      
      m_EquipRent.sREMARK = ""
      m_EquipRent.sRentMoneyType = ""
      m_EquipRent.sRentMoneyName = ""
      m_EquipRent.sInstalType = ""
      
      m_EquipRent.sSignRenterName = txtSignRenterName.Text
      m_EquipRent.sSignRenterPos = txtSignRenterPos.Text
            
      If Trim$(txtSignRenterName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblSignRenterName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         txtSignRenterName.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtSignRenterPos.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblSignRenterPos.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         txtSignRenterPos.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Date_MaskEd(mskDate(CONST_MSK_SIGN_RENTER_DATE), lblDate(CONST_MSK_SIGN_RENTER_DATE), True) Then
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         mskDate(CONST_MSK_SIGN_RENTER_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      m_EquipRent.sSignRenterDate = DateDMY2YMD(mskDate(CONST_MSK_SIGN_RENTER_DATE).Text)
   
      m_EquipRent.sSignLessorName = cboSignLessorName.Text
      m_EquipRent.sSignLessorPos = txtSignLessorPos.Text
            
      If Trim$(cboSignLessorName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblSignLessorName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         cboSignLessorName.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtSignLessorPos.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblSignLessorPos.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         txtSignLessorPos.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Date_MaskEd(mskDate(CONST_MSK_SIGN_LESSOR_DATE), lblDate(CONST_MSK_SIGN_LESSOR_DATE), True) Then
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         mskDate(CONST_MSK_SIGN_LESSOR_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      
      
      If Not ValidateDateFromTo(mskDate(CONST_MSK_DOC_DATE).Text, mskDate(CONST_MSK_SIGN_RENTER_DATE), _
                                lblDate(CONST_MSK_DOC_DATE), lblDate(CONST_MSK_SIGN_RENTER_DATE) & " (ผู้ขออนุญาต)", False, False) Then
         Call GetResMsg(0, "วันที่ (ผู้ขออนุญาต) ต้องไม่น้อยกว่าลงวันที่ขอใช้", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         mskDate(CONST_MSK_SIGN_RENTER_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
           
      If Not ValidateDateFromTo(mskDate(CONST_MSK_DOC_DATE).Text, mskDate(CONST_MSK_SIGN_LESSOR_DATE), _
                                lblDate(CONST_MSK_DOC_DATE), lblDate(CONST_MSK_SIGN_LESSOR_DATE) & "(ผู้อนุญาต)", False, False) Then
         Call GetResMsg(0, "วันที่ (ผู้อนุญาต) ต้องไม่น้อยกว่าลงวันที่ขอใช้", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         mskDate(CONST_MSK_SIGN_LESSOR_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      Dim sumrent As Double
      sumrent = 0
      For i = 0 To m_arrEquip.ItemCount - 1
         
         sumrent = sumrent + CDbl(UnFormat_Number(m_EquipRent.sRentAmt))
         
         If Not ValidateDateFromTo(mskDate(CONST_MSK_DOC_DATE).Text, m_EquipRent.aEquip(i).sConEffDate, _
               lblDate(CONST_MSK_DOC_DATE).Caption, lblDate(CONST_MSK_CON_EFF_DATE).Caption, False) Then
            mLock.UnlockUI
            stbDetail.Click_Tab (0)
            grdEquip.SetFocus
            grdEquip.row = i + 1
            GoTo BEFORE_EXIT
         End If
      Next i
      
      If sumrent = 0 Then
         If MsgBox("ค่าเช่า รวมทั้งสิ้นมีค่าเท่ากับ 0 ต้องการบันทึกหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
            GoTo BEFORE_EXIT
         End If
      End If
            
      cls.AddCombo cboSignLessorName
      If Not cls.Validate Then GoTo BEFORE_EXIT
      
      m_EquipRent.sSignLessorDate = DateDMY2YMD(mskDate(CONST_MSK_SIGN_LESSOR_DATE).Text)
      
      'Insert/Update
      m_EquipRent.sFlagForDohOrg = GetFlagForDohOrg
      m_EquipRent.sFlagRateDoh = GetFlagRateDoh
      m_EquipRent.sFlagConsign = GetFlagConsign
      m_EquipRent.sFlagAppr = FLAG_APPR_O
      If Not E2_InsEquipRent(m_EquipRent, RENT_TYPE_M) Then
         GoTo BEFORE_EXIT
      End If
      
      m_sSignRenterName = m_EquipRent.sSignRenterName
      m_sSignRenterPos = m_EquipRent.sSignRenterPos
      m_sSignLessorName = m_EquipRent.sSignLessorName
      m_sSignLessorPos = m_EquipRent.sSignLessorPos
      
      
   ElseIf mMode = Accept Then
   
      Dim sFlagAppr As String
      If chkApprFlag(0).value = vbChecked Then
         sFlagAppr = FLAG_APPR_Y
      ElseIf chkApprFlag(1).value = vbChecked Then
         sFlagAppr = FLAG_APPR_N
      End If
      If Len(sFlagAppr) = 0 Then
         Call GetResMsg(0, "กรุณาเลือก อนุญาต/ไม่อนุญาต", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      
      If Not E2_ApprEquipRent(m_EquipRent.sRentId, sFlagAppr) Then
         mLock.UnlockUI
         txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   'Clear
   Dim sDocNo As String
   sDocNo = m_EquipRent.sDocNo
   Call ClearEquipRent(bClearDocNo:=False)
   Call SetMode(Initial)
   
   'Refresh
   Dim pEquipRent As tEquipRentInfo
   If Not E2_GetEquipRent(sDocNo, RENT_TYPE_M, pEquipRent) Then
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call FillEquipRent(pEquipRent, bFillDocNo:=True)
   Call SetMode(Initial)
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Function CalRentTime() As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
CalRentTime = False
   If txtEquipRentTime(0).tag = "H" Then GoTo BEFORE_EXIT
   
   If txtEquipRentTime(0).tag = "" Or (mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , , , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(2).Text, False, , , , False) Then
      mLock.UnlockUI
      mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   
   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT

   
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TYPE_CODE", txtEquipRentTime(0).tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_FROM_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TO_DATE", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_DAYS", Trim$(txtEquipRentTime(1).Text)) Then GoTo BEFORE_EXIT
   
   If txtEquipRentTime(0).tag = "M" Or txtEquipRentTime(0).tag = "A" Then
      If Not SASDAddVar(gSASc, pSASD_In, "RENT_MONTHS", Trim$(txtEquipRentTime(0).Text)) Then GoTo BEFORE_EXIT
   ElseIf txtEquipRentTime(0).tag = "W" Then
      If Not SASDAddVar(gSASc, pSASD_In, "RENT_WEEKS", Trim$(txtEquipRentTime(0).Text)) Then GoTo BEFORE_EXIT
   ElseIf txtEquipRentTime(0).tag = "D" Then
      If Not SASDAddVar(gSASc, pSASD_In, "RENT_DAYS", Trim$(txtEquipRentTime(0).Text)) Then GoTo BEFORE_EXIT
   End If
   
   
   If Not CallService(gSASc, "E2_CalRentTime", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If val(gSASc.SASDGetValue(pSASD_Out, "RET_CODE")) <> 0 Then GoTo BEFORE_EXIT
   
   txtEquipRentTime(1).Text = val(gSASc.SASDGetValue(pSASD_Out, "RENT_DAYS"))
   If txtEquipRentTime(0).tag = "M" Or txtEquipRentTime(0).tag = "A" Then
      txtEquipRentTime(0).Text = val(gSASc.SASDGetValue(pSASD_Out, "RENT_MONTHS"))
   ElseIf txtEquipRentTime(0).tag = "W" Then
      txtEquipRentTime(0).Text = val(gSASc.SASDGetValue(pSASD_Out, "RENT_WEEKS"))
   ElseIf txtEquipRentTime(0).tag = "D" Then
      txtEquipRentTime(0).Text = val(gSASc.SASDGetValue(pSASD_Out, "RENT_DAYS"))
      txtEquipRentTime(1).Text = ""
   End If
   mskDate(1).Text = IIf(gSASc.SASDGetValue(pSASD_Out, "RENT_FROM_DATE") = "", gConstMskDate, ThaiDate(gSASc.SASDGetValue(pSASD_Out, "RENT_FROM_DATE")))
   mskDate(2).Text = IIf(gSASc.SASDGetValue(pSASD_Out, "RENT_TO_DATE") = "", gConstMskDate, ThaiDate(gSASc.SASDGetValue(pSASD_Out, "RENT_TO_DATE")))

CalRentTime = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Call gErrhandler.LogError(MODULE_NAME, "CalRentTime")
   Err.Raise gErrhandler.LastErrNo, "CalRentTime", gErrhandler.LastErrMsg
End Function

Private Sub OnCmdPrint()
On Error GoTo ErrHandle

   Dim errcode As Long
   Dim cls As clsReport

   Set cls = New clsRptEMSF204
  

   Load frmPreview
   Set cls.VSPrinter = frmPreview.mSVSP

   Call cls.AddParam(Trim(txtDocNo.Text), "DOC_NO")
   Call cls.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call cls.AddParam(gUser.ORG_ID, "ORG_ID")
   Call cls.AddParam(gUser.Org_Center, "ORG_CENTER")
   Call cls.AddParam(RENT_TYPE_M, "RENT_TYPE")

   If Not cls.Prints(errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdPrint")
   Err.Raise gErrhandler.LastErrNo, "OnCmdPrint", gErrhandler.LastErrMsg
End Sub
