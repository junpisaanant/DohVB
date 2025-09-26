VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS201 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7665
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11910
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   ScaleHeight     =   7665
   ScaleWidth      =   11910
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdAct 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Index           =   6
      Left            =   6870
      TabIndex        =   149
      Top             =   6840
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "ยืนยัน"
      Height          =   375
      Index           =   5
      Left            =   6890
      TabIndex        =   148
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   153
      Top             =   -90
      Width           =   11865
      Begin VB.CommandButton cmdRentOld 
         Caption         =   "สัญญาเช่าเดิม"
         Height          =   310
         Left            =   9840
         TabIndex        =   168
         TabStop         =   0   'False
         Top             =   980
         Width           =   1625
      End
      Begin VB.CheckBox chkApprFlag 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ไม่ให้เช่า"
         Enabled         =   0   'False
         Height          =   285
         Index           =   1
         Left            =   8640
         TabIndex        =   17
         Top             =   965
         Width           =   1320
      End
      Begin VB.CheckBox chkApprFlag 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ให้เช่า"
         Enabled         =   0   'False
         Height          =   285
         Index           =   0
         Left            =   7800
         TabIndex        =   16
         Top             =   965
         Width           =   915
      End
      Begin VB.ComboBox cboRenterType 
         Height          =   315
         ItemData        =   "frmEMSS201.frx":0000
         Left            =   1140
         List            =   "frmEMSS201.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   600
         Width           =   2040
      End
      Begin VB.CommandButton cmdRenterCode 
         Caption         =   "..."
         Height          =   300
         Left            =   3840
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   600
         Width           =   345
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   315
         Left            =   180
         TabIndex        =   154
         Top             =   6375
         Width           =   11415
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   136
            TabStop         =   0   'False
            Top             =   15
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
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
            TabIndex        =   138
            TabStop         =   0   'False
            Top             =   15
            Width           =   1890
            _ExtentX        =   3334
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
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
            TabIndex        =   140
            TabStop         =   0   'False
            Top             =   15
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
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
            TabIndex        =   142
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
            TabIndex        =   101
            Top             =   60
            Width           =   555
         End
         Begin VB.Label lblCreateDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2760
            TabIndex        =   137
            Top             =   60
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8550
            TabIndex        =   141
            Top             =   60
            Width           =   990
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5775
            TabIndex        =   139
            Top             =   60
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
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   600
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
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   600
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
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   4200
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   600
         Width           =   2175
         _ExtentX        =   3836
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
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   3300
         TabIndex        =   8
         Top             =   600
         Width           =   540
         _ExtentX        =   953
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
      Begin EMS.SmartTextBox txtApprOrgName 
         Height          =   315
         Left            =   7815
         TabIndex        =   12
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
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   375
         Left            =   135
         TabIndex        =   157
         Top             =   1140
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
         BackColor       =   &H00FFF0E1&
         Height          =   4855
         Index           =   0
         Left            =   90
         TabIndex        =   18
         Top             =   1500
         Width           =   11475
         Begin GridEX20.GridEX grdEquip 
            Height          =   1695
            Left            =   120
            TabIndex        =   19
            Top             =   190
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   2990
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
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS201.frx":0004
            Column(2)       =   "frmEMSS201.frx":00CC
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS201.frx":0170
            FormatStyle(2)  =   "frmEMSS201.frx":0250
            FormatStyle(3)  =   "frmEMSS201.frx":03AC
            FormatStyle(4)  =   "frmEMSS201.frx":045C
            FormatStyle(5)  =   "frmEMSS201.frx":0510
            FormatStyle(6)  =   "frmEMSS201.frx":05E8
            FormatStyle(7)  =   "frmEMSS201.frx":06A0
            ImageCount      =   0
            PrinterProperties=   "frmEMSS201.frx":06C0
         End
         Begin VB.Frame fraEquipDetail 
            BackColor       =   &H00FFF0E1&
            Height          =   3045
            Left            =   120
            TabIndex        =   20
            Top             =   1780
            Width           =   11295
            Begin EMS.SmartTextBox txtEquipWorkOrgName 
               Height          =   315
               Left            =   2850
               TabIndex        =   53
               TabStop         =   0   'False
               Top             =   1950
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
            Begin VB.CheckBox chkGather 
               BackColor       =   &H00E8EFE0&
               Caption         =   "เหมาหมวด"
               Height          =   285
               Left            =   1710
               TabIndex        =   21
               Top             =   150
               Width           =   2055
            End
            Begin VB.CommandButton cmdEquipWorkOrg 
               Caption         =   "..."
               Height          =   300
               Left            =   2490
               Style           =   1  'Graphical
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   1950
               Width           =   315
            End
            Begin EMS.SmartTextBox txtEquipRentTime 
               Height          =   315
               Index           =   1
               Left            =   8550
               TabIndex        =   42
               Top             =   1230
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
            Begin EMS.SmartTextBox txtEquipOrgName 
               Height          =   315
               Left            =   5700
               TabIndex        =   27
               TabStop         =   0   'False
               Top             =   510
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
               TabIndex        =   26
               TabStop         =   0   'False
               Top             =   510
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
               TabIndex        =   69
               TabStop         =   0   'False
               Top             =   150
               Width           =   1425
            End
            Begin VB.CommandButton cmdEquipRentDetail 
               Caption         =   "รายละเอียดค่าเช่า"
               Height          =   300
               Left            =   9825
               TabIndex        =   73
               Top             =   2670
               Width           =   1425
            End
            Begin VB.ComboBox cboEquipWorkType 
               Height          =   315
               ItemData        =   "frmEMSS201.frx":0898
               Left            =   1710
               List            =   "frmEMSS201.frx":089A
               Style           =   2  'Dropdown List
               TabIndex        =   37
               Top             =   1230
               Width           =   750
            End
            Begin VB.ComboBox cboEquipRentType 
               Height          =   315
               ItemData        =   "frmEMSS201.frx":089C
               Left            =   1710
               List            =   "frmEMSS201.frx":089E
               Style           =   2  'Dropdown List
               TabIndex        =   29
               Top             =   870
               Width           =   1740
            End
            Begin VB.CommandButton cmdEquipAct 
               Caption         =   "เพิ่มรายการ"
               Height          =   300
               Index           =   1
               Left            =   9825
               TabIndex        =   70
               Top             =   510
               Width           =   1425
            End
            Begin VB.CommandButton cmdEquipAct 
               Caption         =   "แก้ไขรายการ"
               Height          =   300
               Index           =   2
               Left            =   9825
               TabIndex        =   71
               Top             =   870
               Width           =   1425
            End
            Begin VB.CommandButton cmdEquipAct 
               Caption         =   "ลบรายการ"
               Height          =   300
               Index           =   3
               Left            =   9825
               TabIndex        =   72
               Top             =   1230
               Width           =   1425
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   2
               Left            =   9060
               Style           =   1  'Graphical
               TabIndex        =   35
               TabStop         =   0   'False
               Top             =   870
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   1
               Left            =   6105
               Style           =   1  'Graphical
               TabIndex        =   32
               TabStop         =   0   'False
               Top             =   870
               Width           =   315
            End
            Begin VB.CommandButton cmdEquipDohNo 
               Caption         =   "..."
               Height          =   300
               Left            =   3450
               Style           =   1  'Graphical
               TabIndex        =   24
               TabStop         =   0   'False
               Top             =   510
               Width           =   315
            End
            Begin VB.CheckBox chkEquipDriveFlag 
               BackColor       =   &H00E8EFE0&
               Caption         =   "อัตราพนักงานขับ/ควบคุม"
               Height          =   255
               Left            =   1710
               TabIndex        =   57
               Top             =   2310
               Width           =   2130
            End
            Begin MSMask.MaskEdBox mskEquipDohNo 
               Height          =   300
               Left            =   1710
               TabIndex        =   23
               Top             =   510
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
               TabIndex        =   40
               Top             =   1230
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
            Begin EMS.SmartTextBox txtEquipWorkTypeName 
               Height          =   315
               Left            =   2475
               TabIndex        =   38
               TabStop         =   0   'False
               Top             =   1230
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   1
               Left            =   4920
               TabIndex        =   31
               Top             =   870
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
               TabIndex        =   34
               Top             =   870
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
               TabIndex        =   48
               TabStop         =   0   'False
               Top             =   1590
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
               TabIndex        =   55
               TabStop         =   0   'False
               Top             =   1950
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
               TabIndex        =   64
               Top             =   2670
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
            Begin EMS.SmartTextBox txtEquipRentGroupName 
               Height          =   315
               Left            =   2475
               TabIndex        =   46
               TabStop         =   0   'False
               Top             =   1590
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
               TabIndex        =   58
               TabStop         =   0   'False
               Top             =   2310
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
               TabIndex        =   66
               TabStop         =   0   'False
               Top             =   2670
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
               TabIndex        =   61
               TabStop         =   0   'False
               Top             =   2310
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
               TabIndex        =   51
               Top             =   1950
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
               TabIndex        =   158
               TabStop         =   0   'False
               Top             =   150
               Width           =   1425
            End
            Begin VB.CommandButton cmdEquipCancel 
               Caption         =   "ยกเลิกรายการ"
               Height          =   300
               Left            =   9450
               TabIndex        =   159
               TabStop         =   0   'False
               Top             =   510
               Width           =   1425
            End
            Begin EMS.SmartTextBox txtEquipWorkPlace 
               Height          =   315
               Left            =   1710
               TabIndex        =   160
               Top             =   1950
               Visible         =   0   'False
               Width           =   4950
               _ExtentX        =   8731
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
               TabIndex        =   45
               TabStop         =   0   'False
               Top             =   1590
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
            Begin EMS.SmartTextBox txtSetQuantity 
               Height          =   315
               Left            =   6360
               TabIndex        =   22
               TabStop         =   0   'False
               Top             =   150
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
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
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Left            =   4920
               TabIndex        =   167
               TabStop         =   0   'False
               Top             =   150
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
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
            Begin EMS.SmartTextBox txtEquipOTRate 
               Height          =   315
               Left            =   9825
               TabIndex        =   170
               TabStop         =   0   'False
               Top             =   2310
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
            Begin VB.Label lblEquipRentRate 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "อัตราค่าเช่าเกินเวลา (บาท/ช.ม.)"
               ForeColor       =   &H00000000&
               Height          =   405
               Index           =   2
               Left            =   9825
               TabIndex        =   171
               Top             =   1890
               Width           =   1455
            End
            Begin VB.Label lblBudgetYear 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3945
               TabIndex        =   166
               Top             =   150
               Width           =   870
            End
            Begin VB.Label lblTotalGather 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "หมวด"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   7140
               TabIndex        =   165
               Top             =   150
               Width           =   405
            End
            Begin VB.Label lblTotalGather 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   5760
               TabIndex        =   164
               Top             =   150
               Width           =   495
            End
            Begin VB.Label lblEquipRentTime 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   2
               Left            =   9075
               TabIndex        =   43
               Top             =   1260
               Width           =   495
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ต้องการเช่าถึงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   2
               Left            =   6525
               TabIndex        =   33
               Top             =   900
               Width           =   1335
            End
            Begin VB.Label lblDate 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ต้องการเช่า"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   1
               Left            =   3720
               TabIndex        =   30
               Top             =   900
               Width           =   1095
            End
            Begin VB.Label lblEquipOrgCode 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์ฯต้นสังกัด"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3660
               TabIndex        =   25
               Top             =   510
               Width           =   1155
            End
            Begin VB.Label lblEquipDriveAmt 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าพนักงานขับ/ควบคุม"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   6285
               TabIndex        =   60
               Top             =   2310
               Width           =   1575
            End
            Begin VB.Label lblEquipDriveAmt 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   9075
               TabIndex        =   62
               Top             =   2310
               Width           =   285
            End
            Begin VB.Label lblEquipRentGroup 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัส-กลุ่มเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   90
               TabIndex        =   44
               Top             =   1620
               Width           =   1575
            End
            Begin VB.Label lblEquipRentType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทค่าเช่า"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   675
               TabIndex        =   28
               Top             =   900
               Width           =   990
            End
            Begin VB.Label lblEquipTransport 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ/จัดส่งโดย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   270
               TabIndex        =   63
               Top             =   2670
               Width           =   1395
            End
            Begin VB.Label lblEquipWorkOrg 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "พื้นที่ปฏิบัติงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   290
               TabIndex        =   50
               Top             =   1950
               Width           =   1395
            End
            Begin VB.Label lblEquipRentRate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "อัตราค่าเช่า"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   0
               Left            =   7005
               TabIndex        =   47
               Top             =   1620
               Width           =   855
            End
            Begin VB.Label lblEquipRentRate 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   315
               Index           =   1
               Left            =   9075
               TabIndex        =   49
               Top             =   1620
               Width           =   855
            End
            Begin VB.Label lblEquipRentAmt 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าเช่า"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   0
               Left            =   7335
               TabIndex        =   54
               Top             =   1950
               Width           =   525
            End
            Begin VB.Label lblEquipRentAmt 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   315
               Index           =   1
               Left            =   9075
               TabIndex        =   56
               Top             =   1950
               Width           =   375
            End
            Begin VB.Label lblEquipWorkType 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   36
               Top             =   1260
               Width           =   1155
            End
            Begin VB.Label lblEquipRentTime 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ระยะเวลาที่เช่า"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   0
               Left            =   6120
               TabIndex        =   39
               Top             =   1260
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
               TabIndex        =   67
               Top             =   510
               Width           =   1575
            End
            Begin VB.Label lblEquipRentTime 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   1
               Left            =   7920
               TabIndex        =   41
               Top             =   1260
               Width           =   585
            End
            Begin VB.Label lblEquipDriveRate 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5115
               TabIndex        =   59
               Top             =   2310
               Width           =   285
            End
            Begin VB.Label lblEquipSumRent 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   315
               Index           =   1
               Left            =   9075
               TabIndex        =   68
               Top             =   2670
               Width           =   375
            End
            Begin VB.Label lblEquipSumRent 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมทั้งหมด"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   7080
               TabIndex        =   65
               Top             =   2670
               Width           =   780
            End
         End
         Begin VB.Label Label63 
            BackColor       =   &H00FFF0E1&
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   9405
            TabIndex        =   155
            Top             =   990
            Width           =   465
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00FFF0E1&
         Height          =   4845
         Index           =   1
         Left            =   90
         TabIndex        =   74
         Top             =   1500
         Visible         =   0   'False
         Width           =   11475
         Begin VB.CommandButton cmdAdjInstalNo 
            Caption         =   "แก้ไขวันที่เก็บค่าเช่า"
            Height          =   375
            Left            =   9480
            TabIndex        =   163
            Top             =   960
            Width           =   1755
         End
         Begin VB.CheckBox chkAdjInstalNo 
            BackColor       =   &H00E8EFE0&
            Height          =   315
            Index           =   0
            Left            =   7290
            TabIndex        =   84
            Top             =   960
            Width           =   2055
         End
         Begin VB.CheckBox chkAdjInstalNo 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เก็บตามวันที่ในสัญญา"
            Height          =   315
            Index           =   1
            Left            =   5370
            TabIndex        =   83
            Top             =   960
            Width           =   1875
         End
         Begin VB.CommandButton cmdBail 
            Caption         =   "..."
            Height          =   315
            Left            =   1440
            TabIndex        =   162
            Top             =   3030
            Visible         =   0   'False
            Width           =   435
         End
         Begin VB.CommandButton cmdDiscount 
            Caption         =   "..."
            Height          =   315
            Left            =   1440
            TabIndex        =   161
            Top             =   1950
            Visible         =   0   'False
            Width           =   435
         End
         Begin EMS.SmartTextBox txtDiscountPercent 
            Height          =   315
            Left            =   4425
            TabIndex        =   95
            Top             =   2010
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   100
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
         Begin VB.ComboBox cboInstalType 
            Height          =   315
            ItemData        =   "frmEMSS201.frx":08A0
            Left            =   2475
            List            =   "frmEMSS201.frx":08A2
            Style           =   2  'Dropdown List
            TabIndex        =   82
            Top             =   930
            Width           =   2835
         End
         Begin EMS.SmartTextBox txtBailAmt 
            Height          =   315
            Left            =   6420
            TabIndex        =   114
            Top             =   3090
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtBailPercent 
            Height          =   315
            Left            =   4425
            TabIndex        =   111
            Top             =   3090
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   100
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
         Begin VB.CheckBox chkDiscountFlag 
            BackColor       =   &H00E8EFE0&
            Caption         =   " ส่วนลด(ทั้งสัญญา)"
            Height          =   255
            Left            =   1920
            TabIndex        =   94
            Top             =   1995
            Value           =   1  'Checked
            Width           =   2490
         End
         Begin VB.CheckBox chkBailFlag 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ค่าประกันสัญญา(เก็บครั้งเดียว)"
            Height          =   255
            Left            =   1920
            TabIndex        =   110
            Top             =   3105
            Value           =   1  'Checked
            Width           =   2490
         End
         Begin EMS.SmartTextBox txtRentMoneyName 
            Height          =   315
            Left            =   3600
            TabIndex        =   80
            Top             =   570
            Width           =   7620
            _ExtentX        =   13441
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
         Begin VB.ComboBox cboRentMoneyType 
            Height          =   315
            ItemData        =   "frmEMSS201.frx":08A4
            Left            =   840
            List            =   "frmEMSS201.frx":08A6
            Style           =   2  'Dropdown List
            TabIndex        =   78
            Top             =   570
            Width           =   1710
         End
         Begin VB.Frame fraSign 
            BackColor       =   &H00FFF0E1&
            Caption         =   "ลงชื่อสัญญาเช่า"
            Height          =   1305
            Left            =   135
            TabIndex        =   116
            Top             =   3420
            Width           =   11055
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   7170
               Style           =   1  'Graphical
               TabIndex        =   130
               TabStop         =   0   'False
               Top             =   885
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   2940
               Style           =   1  'Graphical
               TabIndex        =   123
               TabStop         =   0   'False
               Top             =   885
               Width           =   315
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   3
               Left            =   1770
               TabIndex        =   122
               Top             =   885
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
               Left            =   1770
               TabIndex        =   120
               Top             =   525
               Width           =   2055
               _ExtentX        =   3625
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   4
               Left            =   6000
               TabIndex        =   129
               Top             =   885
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
               Left            =   6000
               TabIndex        =   127
               Top             =   525
               Width           =   2055
               _ExtentX        =   3625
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
            Begin EMS.SmartTextBox txtSignRenterName 
               Height          =   315
               Left            =   1755
               TabIndex        =   118
               Top             =   165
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
               Left            =   6000
               TabIndex        =   125
               Top             =   150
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
            Begin VB.Label lblSignRenterName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้เช่า"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1305
               TabIndex        =   117
               Top             =   165
               Width           =   360
            End
            Begin VB.Label lblSignLessorName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ให้เช่า"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   5040
               TabIndex        =   124
               Top             =   165
               Width           =   855
            End
            Begin VB.Label lblSignLessorPos 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   5280
               TabIndex        =   126
               Top             =   525
               Width           =   615
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   4
               Left            =   5280
               TabIndex        =   128
               Top             =   885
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
               Left            =   1050
               TabIndex        =   121
               Top             =   885
               Width           =   615
            End
            Begin VB.Label lblSignRenterPos 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1050
               TabIndex        =   119
               Top             =   525
               Width           =   615
            End
         End
         Begin EMS.SmartTextBox txtDiscountAmt 
            Height          =   315
            Left            =   6435
            TabIndex        =   98
            Top             =   2010
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtTotalRentAmt 
            Height          =   315
            Left            =   2475
            TabIndex        =   86
            TabStop         =   0   'False
            Top             =   1290
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtTotalDriveAmt 
            Height          =   315
            Left            =   6435
            TabIndex        =   89
            TabStop         =   0   'False
            Top             =   1290
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtAmtAfterDiscount 
            Height          =   315
            Left            =   6435
            TabIndex        =   102
            TabStop         =   0   'False
            Top             =   2370
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtTotalSumRent 
            Height          =   315
            Left            =   6435
            TabIndex        =   92
            TabStop         =   0   'False
            Top             =   1650
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtNetRentAmt 
            Height          =   315
            Left            =   6435
            TabIndex        =   108
            TabStop         =   0   'False
            Top             =   2730
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtVatPercent 
            Height          =   315
            Left            =   4425
            TabIndex        =   105
            TabStop         =   0   'False
            Top             =   2730
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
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
            Left            =   840
            TabIndex        =   76
            Top             =   210
            Width           =   10380
            _ExtentX        =   18309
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
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   75
            Top             =   240
            Width           =   675
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   17
            Left            =   4905
            TabIndex        =   106
            Top             =   2760
            Width           =   255
         End
         Begin VB.Label lblVatPercent 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวม VAT"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   19
            Left            =   3675
            TabIndex        =   104
            Top             =   2760
            Width           =   675
         End
         Begin VB.Label lblNetRentAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เป็นเงินสุทธิ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   5475
            TabIndex        =   107
            Top             =   2760
            Width           =   855
         End
         Begin VB.Label lblNetRentAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   7830
            TabIndex        =   109
            Top             =   2760
            Width           =   375
         End
         Begin VB.Label lblTotalSumRent 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   7830
            TabIndex        =   93
            Top             =   1650
            Width           =   375
         End
         Begin VB.Label lblTotalSumRent 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมค่าเช่าและพนักงานขับ/ควบคุม"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   3960
            TabIndex        =   91
            Top             =   1650
            Width           =   2400
         End
         Begin VB.Label lblAmtAfterDiscount 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   7830
            TabIndex        =   103
            Top             =   2370
            Width           =   375
         End
         Begin VB.Label lblAmtAfterDiscount 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมทั้งหมด"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   5235
            TabIndex        =   100
            Top             =   2370
            Width           =   1095
         End
         Begin VB.Label lblTotalDriveAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   7830
            TabIndex        =   90
            Top             =   1290
            Width           =   375
         End
         Begin VB.Label lblTotalRentAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   3930
            TabIndex        =   87
            Top             =   1290
            Width           =   375
         End
         Begin VB.Label lblTotalRentAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมค่าเช่าเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   720
            TabIndex        =   85
            Top             =   1290
            Width           =   1695
         End
         Begin VB.Label lblTotalDriveAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมค่าพนักงานขับ/ควบคุม"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   4500
            TabIndex        =   88
            Top             =   1290
            Width           =   1860
         End
         Begin VB.Label lblInstalType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "งวดการเก็บค่าเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1080
            TabIndex        =   81
            Top             =   960
            Width           =   1335
         End
         Begin VB.Label lblDiscountAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   7830
            TabIndex        =   99
            Top             =   2010
            Width           =   375
         End
         Begin VB.Label lblBailAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   7830
            TabIndex        =   115
            Top             =   3120
            Width           =   375
         End
         Begin VB.Label lblDiscountAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "เป็นจำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   5160
            TabIndex        =   97
            Top             =   2010
            Width           =   1095
         End
         Begin VB.Label lblBailAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "เป็นจำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   5235
            TabIndex        =   113
            Top             =   3120
            Width           =   1095
         End
         Begin VB.Label lblDiscountPercent 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4905
            TabIndex        =   96
            Top             =   2010
            Width           =   255
         End
         Begin VB.Label lblBailPercent 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4905
            TabIndex        =   112
            Top             =   3090
            Width           =   255
         End
         Begin VB.Label lblRentMoneyName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเงิน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2400
            TabIndex        =   79
            Top             =   600
            Width           =   1095
         End
         Begin VB.Label lblRentMoneyType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "เก็บเงินที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   77
            Top             =   600
            Width           =   660
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00FFF0E1&
         Height          =   4845
         Index           =   2
         Left            =   90
         TabIndex        =   131
         Top             =   1500
         Visible         =   0   'False
         Width           =   11475
         Begin GridEX20.GridEX grdInstal 
            Height          =   1755
            Left            =   90
            TabIndex        =   133
            Top             =   450
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   3096
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS201.frx":08A8
            Column(2)       =   "frmEMSS201.frx":0970
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS201.frx":0A14
            FormatStyle(2)  =   "frmEMSS201.frx":0AF4
            FormatStyle(3)  =   "frmEMSS201.frx":0C2C
            FormatStyle(4)  =   "frmEMSS201.frx":0CDC
            FormatStyle(5)  =   "frmEMSS201.frx":0D90
            FormatStyle(6)  =   "frmEMSS201.frx":0E68
            FormatStyle(7)  =   "frmEMSS201.frx":0F20
            ImageCount      =   0
            PrinterProperties=   "frmEMSS201.frx":0FB4
         End
         Begin GridEX20.GridEX grdInstalDetail 
            Height          =   2115
            Left            =   90
            TabIndex        =   135
            Top             =   2610
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   3731
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS201.frx":118C
            Column(2)       =   "frmEMSS201.frx":1254
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS201.frx":12F8
            FormatStyle(2)  =   "frmEMSS201.frx":13D8
            FormatStyle(3)  =   "frmEMSS201.frx":1534
            FormatStyle(4)  =   "frmEMSS201.frx":15E4
            FormatStyle(5)  =   "frmEMSS201.frx":1698
            FormatStyle(6)  =   "frmEMSS201.frx":1770
            FormatStyle(7)  =   "frmEMSS201.frx":1828
            ImageCount      =   0
            PrinterProperties=   "frmEMSS201.frx":1848
         End
         Begin VB.Label lblInstalmentDetail 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียดงวดการเก็บเงิน"
            Height          =   240
            Left            =   135
            TabIndex        =   134
            Top             =   2385
            Width           =   3210
         End
         Begin VB.Label lblInstalment 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "งวดการเก็บเงิน"
            Height          =   240
            Left            =   120
            TabIndex        =   132
            Top             =   240
            Width           =   3210
         End
      End
      Begin EMS_Control.SmartTab stbDetailOld 
         Height          =   375
         Left            =   135
         TabIndex        =   169
         Top             =   1140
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
      Begin VB.Label lblApprOrgName 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ผู้อนุมัติ"
         Height          =   195
         Left            =   6870
         TabIndex        =   11
         Top             =   300
         Width           =   870
      End
      Begin VB.Label lblRenterOrgHeader 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   6510
         TabIndex        =   13
         Top             =   630
         Width           =   1260
      End
      Begin VB.Label lblRenterType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   765
         TabIndex        =   6
         Top             =   630
         Width           =   360
      End
      Begin VB.Label lblDate 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   3690
         TabIndex        =   3
         Top             =   270
         Width           =   555
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่สัญญาเช่า"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   60
         TabIndex        =   0
         Top             =   240
         Width           =   1050
      End
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "เพิ่ม"
      Height          =   375
      Index           =   0
      Left            =   0
      TabIndex        =   143
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "แก้ไข"
      Height          =   375
      Index           =   1
      Left            =   1380
      TabIndex        =   144
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "ลบ"
      Height          =   375
      Index           =   2
      Left            =   2760
      TabIndex        =   145
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   150
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "ค้นหา"
      Height          =   375
      Index           =   3
      Left            =   4140
      TabIndex        =   146
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "พิมพ์"
      Height          =   375
      Index           =   4
      Left            =   5520
      TabIndex        =   147
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   152
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   151
      Top             =   6690
      Visible         =   0   'False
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
      TabIndex        =   156
      Top             =   0
      Width           =   1095
   End
End
Attribute VB_Name = "frmEMSS201"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS201"
Private Const SCREEN_ID = "EMSS201"
Private Const TITLE_NAME = "การขอเช่าเครื่องจักรกล"
Private mSCREEN_NO As String

Private Const ADJ_INSTAL_NONE = 1
Private Const ADJ_INSTAL_YES = 0

Private Const SERVICE_OPTION_INSERT As String = "I"
Private Const SERVICE_OPTION_UPDATE As String = "U"

Private Const EQUIP_RENT_TYPE_YEARLY As String = "A"
Private Const EQUIP_RENT_TYPE_MONTHLY As String = "M"
Private Const EQUIP_RENT_TYPE_WEEKLY As String = "W"
Private Const EQUIP_RENT_TYPE_DAILY As String = "D"
Private Const EQUIP_RENT_TYPE_HOURLY As String = "H"

Private Const RENT_MONEY_TYPE_C As String = "C" 'ส่วนกลาง
Private Const RENT_MONEY_TYPE_P As String = "P" 'คลังจังหวัด

Private Const INSTAL_TYPE_1 As String = "1"
Private Const INSTAL_TYPE_2 As String = "2"
Private Const INSTAL_TYPE_3 As String = "3"

Private Const FLAG_RATE_DOH_I As String = "I"
Private Const FLAG_RATE_DOH_O As String = "O"

Private Const FLAG_FOR_DOH_ORG_Y As String = "Y"
Private Const FLAG_FOR_DOH_ORG_N As String = "N"

Private Const FLAG_APPR_O As String = "O"    'จัดทำข้อมูล
Private Const FLAG_APPR_Y As String = "Y"    'ผ่านการอนุมัติแล้ว
Private Const FLAG_APPR_N As String = "N"    'ยังไม่ผ่านการอนุมัติ

Private Const FLAG_CONSIGN_Y As String = "Y" 'ส่วนกลางเป็นผู้อนุมัติ
Private Const FLAG_CONSIGN_N As String = "N" 'ระดับสำนักงานเป็นผู้อนุมัติ

Private Const CANCEL_FLAG_Y As String = "Y"
Private Const CANCEL_FLAG_N As String = "N"

Private Const CONST_RENT_AMT = 0
Private Const CONST_OT_AMT = 1
Private Const CONST_CAL_AMT = 2
Private Const CONST_FINE_AMT = 3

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
Private Const CONST_EQUIP_OT_RATE = 7         'อัตราค่าเช่าเกินเวลา
Private Const CONST_EQUIP_DRIVE_AMT = 8         'ค่าคนขับ/ควบคุม
Private Const CONST_EQUIP_SUM_RENT = 9          'รวมทั้งหมด
Private Const CONST_EQUIP_WORK_TYPE = 10         'ประเภทงาน
Private Const CONST_EQUIP_COL_COUNT = 11

Private Const CONST_INSTAL_NO = 0               'งวดที่
Private Const CONST_INSTAL_RENT_DAYS = 1        'จำนวนวัน
Private Const CONST_INSTAL_FROM_DATE = 2        'งวดเก็บเงิน จากวันที่
Private Const CONST_INSTAL_TO_DATE = 3          'ถึงวันที่
Private Const CONST_INSTAL_4 = 4                'วันที่เก็บเงินตามงวด
Private Const CONST_INSTAL_5 = 5                'ค่าเช่าตามงวด
Private Const CONST_INSTAL_6 = 6                'ค่าเช่าที่ทำงานเกินเวลา
Private Const CONST_INSTAL_7 = 7                'ค่าเช่าที่ใช้จริง
Private Const CONST_INSTAL_8 = 8                'ค่าปรับ
Private Const CONST_INSTAL_SUM_INSTALL = 9              'SUM
Private Const CONST_INSTAL_CAL_INSTAL_RENT_ID = 10
Private Const CONST_INSTAL_COL_COUNT = 11

Private Const CONST_INSTAL_D_NO = 0             'งวดที่
Private Const CONST_INSTAL_D_DOH_NO = 1      'หมายเลเครื่องจักรกล
Private Const CONST_INSTAL_D_RENT_TYPE_CODE = 2 'ประเภทค่าเช่า
Private Const CONST_INSTAL_D_RENT_DAYS = 3      'ค่าเช่า จำนวน
Private Const CONST_INSTAL_D_RENT_FROM_DATE = 4 'คิดค่าเช่าจากวันที่
Private Const CONST_INSTAL_D_RENT_TO_DATE = 5   'ถึงวันที่
Private Const CONST_INSTAL_D_OT_AMT = 6              'ค่าเช่าที่ใช้จริง
Private Const CONST_INSTAL_D_7 = 7              'ค่าเช่าที่ใช้จริง
Private Const CONST_INSTAL_D_8 = 8              'ค่าปรับ
Private Const CONST_INSTAL_D_SUM_INSTALL = 9              'SUM
Private Const CONST_INSTAL_D_SUM_TOTAL = 10              'SUM
Private Const CONST_INSTAL_D_ID = 11             'งวดที่
Private Const CONST_INSTAL_D_DOH_ID = 12 'หมายเลเครื่องจักรกล
Private Const CONST_INSTAL_D_COL_COUNT = 13

Private Enum COL_EQUIP_RENT
   Rent_group = 0
   DOH_NO
   RENT_ORG
   CON_EFF_DATE
   CON_END_DATE
   RENT_TIME
   RENT_RATE
   DRIVE_AMT
   SUM_RENT
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   DOH_ID
   EQ_DOH_NO
   OT_RATE
   count
End Enum

Private Type tInstal
   sNInstalId As String
   sNRentID As String
   sNInstalNo As String
   sNBudgetEquipType As String
   sNCurrentFlag As String
   sNInstalRentDays As String
   sNInstalFromDate As String
   sNInstalToDate As String
   sNInstalInvDate As String
   sNInstalRentAmt As String
   sNInstalDriveAmt As String
   sNInstalDiscountPercent As String
   sNInstalDiscountAmt As String
   sNInstalVatPercent As String
   sNInstalVatAmt As String
   sNNetInstalRentAmt As String
   sNCalInstalRentId As String
   sNCalOTAmt As String
   sNCalInstalRentAmt As String
   sNFineAmt As String
   sNCreateUser As String
   sNCreateDtm As String
   sNUpdateUser As String
   sNUpdateDtm As String
End Type

Private Type tInstalD
   sDInstalDId As String
   sDInstalId As String
   sDDohId As String
   sDRentTypeCode As String
   sDRentMonths As String
   sDRentWeeks As String
   sDRentDays As String
   sDRentTimes As String
   sDCalOTAmt As String
   sDRentAmt As String
   sDFineAmt As String
   sDRentFromDate As String
   sDRentToDate As String
   sDCalInstalRentDId As String
   sDInstalNo As String
   sDDohNo As String
End Type


Private Type tEquipRentInfo
   sRentId As String
   sDocNo As String
   sDocDate As String
   sFlagForDohOrg As String
   sFlagConsign As String
   sFlagAppr As String
   sNewFlag As String
   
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
   sRentKeepDay As String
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
   
   sGatherFlag As String
   sBudgetYear As String
   sSetQuanity As String
   sOTFlag As String
   
   sCanCelFlag As String
   
   aEquip() As tEquipInfo
   nEquip As Long
   
   aInstal() As tInstal
   nInstal As Long
   
   aInstalD() As tInstalD
   nInstalD As Long
   
End Type

Private m_arrGather As CgrdArray

Private m_arrEquip As CgrdArray
Private m_grdEquip As CGridEX
Private m_arrInstal As CgrdArray
Private m_grdInstal As CGridEX
Private m_arrInstalDetail As CgrdArray
Private m_grdInstalDetail As CGridEX

Private m_aWorkType() As tWorkType
Private m_nWorkType As Long
Private m_sVatRate As String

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
Private bFormLoad As Boolean
Private dataOld As Boolean

Private m_bFlagChange As Boolean  ' true = date change false = renttime change

Private m_allCancelBeforeFlag As String

Private WithEvents mFrmEMSS201_3 As frmEMSS201_3
Attribute mFrmEMSS201_3.VB_VarHelpID = -1

Private m_bReadOnly As Boolean

Public Property Let docNo(val As String)
  mDocNo = val
End Property
Public Property Let From_EMSS250(pFrom As Boolean)
   flagEMSS250 = pFrom
End Property
Public Property Let MENU(pFrom As Boolean)
   fMenu = pFrom
End Property

Private Sub OnInstalTypeChange()
On Error GoTo ErrHandle

   Select Case cboInstalType.Text
      Case "เก็บครั้งเดียวเมื่อครบสัญญาเช่า", "":
            chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbUnchecked
            chkAdjInstalNo(ADJ_INSTAL_YES).value = vbUnchecked
            chkAdjInstalNo(ADJ_INSTAL_YES).Caption = "เก็บทุกวันที่ 1"
            chkAdjInstalNo(ADJ_INSTAL_NONE).Enabled = False
            chkAdjInstalNo(ADJ_INSTAL_YES).Enabled = False
            
      Case "เก็บราย 15 วัน", "เก็บรายเดือน":
            chkAdjInstalNo(ADJ_INSTAL_YES).Caption = "เก็บทุกวันที่ 1"
            If cboInstalType.Text = "เก็บราย 15 วัน" Then
               chkAdjInstalNo(ADJ_INSTAL_YES).Caption = chkAdjInstalNo(ADJ_INSTAL_YES).Caption & " , 16"
            End If
            chkAdjInstalNo(ADJ_INSTAL_NONE).Enabled = (mMode = Add Or mMode = edit)
            chkAdjInstalNo(ADJ_INSTAL_YES).Enabled = (mMode = Add Or mMode = edit)
            If mMode = Add Then
               chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbChecked
            ElseIf mMode = edit Then
               If chkAdjInstalNo(ADJ_INSTAL_YES).value = vbUnchecked And _
                  chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbUnchecked Then
                     chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbChecked
               End If
            End If
   End Select
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnInstalTypeChange")
   Err.Raise gErrhandler.LastErrNo, "OnInstalTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub cboInstalType_Click()
On Error GoTo ErrHandle
   Call OnInstalTypeChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInstalType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub chkAdjInstalNo_Click(Index As Integer)
On Error GoTo ErrHandle
   If IsFilling Then Exit Sub
   
   Call LockFilling
   Select Case Index
      Case ADJ_INSTAL_NONE
            If val(chkAdjInstalNo(ADJ_INSTAL_NONE).value) <> 0 Then
               chkAdjInstalNo(ADJ_INSTAL_YES).value = vbUnchecked
            End If
      Case ADJ_INSTAL_YES
            If val(chkAdjInstalNo(ADJ_INSTAL_YES).value) <> 0 Then
               chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbUnchecked
            End If
   End Select
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "chkAdjInstalNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub OnChkGatherChange()
On Error GoTo ErrHandle
   Call LockFilling
   Dim msg As String
      
   If val(chkGather.value) <> 0 Then
      cboRenterType.Text = RENTER_TYPE_DESC_A
      Call OnCboRenterTypeChanged
      txtRenterCode.Text = ""
      m_EquipRent.sRenterCode = ""
      m_EquipRent.sRenterTitleName = ""
      m_EquipRent.sRenterFirstName = ""
      m_EquipRent.sRenterLastName = ""
      txtRenterName.Text = ""
      
      cboInstalType.Text = "เก็บรายเดือน"
      txtRenterCode.Text = ""
      txtRenterName.Text = ""
      txtSignRenterName.Text = ""
      txtSignRenterPos.Text = ""
      DisabledControl cboInstalType
      DisabledControl cboRenterType
      cmdEquipAct(0).Enabled = False
   ElseIf mMode = Add Or mMode = edit Then
      EnabledControl cboRenterType
      EnabledControl cboInstalType
      cmdEquipAct(0).Enabled = True
   End If
     
   If m_arrEquip.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   msg = "ข้อมูลเครื่องจักรกลในสัญญาเช่าทั้งหมดจะถูกล้าง ต้องการเปลี่ยนรูปแบบการเช่าใช่หรือไม่"
   
   If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      If val(chkGather.value) <> 0 Then
         chkGather.value = vbUnchecked
      Else
         chkGather.value = vbChecked
      End If
      
      If val(chkGather.value) <> 0 Then
         cboRenterType.Text = RENTER_TYPE_DESC_A
         Call OnCboRenterTypeChanged
         txtRenterCode.Text = ""
         m_EquipRent.sRenterCode = ""
         m_EquipRent.sRenterTitleName = ""
         m_EquipRent.sRenterFirstName = ""
         m_EquipRent.sRenterLastName = ""
         txtRenterName.Text = ""
         
         cboInstalType.Text = "เก็บรายเดือน"
         DisabledControl cboInstalType
         DisabledControl cboRenterType
         cmdEquipAct(0).Enabled = False
      ElseIf mMode = Add Or mMode = edit Then
         EnabledControl cboRenterType
         EnabledControl cboInstalType
         cmdEquipAct(0).Enabled = True
      End If
      
      GoTo BEFORE_EXIT
   End If
   
   
   txtBudgetYear.Text = ""
   txtSetQuantity.Text = ""
   m_arrGather.Clear
   
   
   Erase m_EquipRent.aEquip
   m_EquipRent.nEquip = 0
   Call LockFilling
   m_arrEquip.Clear
   m_grdEquip.Rebind
   Call OnReCalculateSumAmt
   Call UnLockFilling
   On Error GoTo ErrHandle
   Call OnGrdEquipRowChanged

BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnChkGatherChange")
   Err.Raise gErrhandler.LastErrNo, "OnChkGatherChange", gErrhandler.LastErrMsg
End Sub
Private Sub chkGather_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If IsFilling Then GoTo BEFORE_EXIT
   Call OnChkGatherChange
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkGather_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CopyDataToGatherArray()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim pData() As String
   
   m_arrGather.Clear
   
   
   
   For i = 0 To m_arrEquip.ItemCount - 1
      ReDim pData(0 To COL_EQUIP_RENT.count) As String
      With m_EquipRent.aEquip(i)
      pData(COL_EQUIP_RENT.Rent_group) = .sEqTypeCode & "-" & .sRentGroupCode & " " & .sRentGroupName
      pData(COL_EQUIP_RENT.DOH_NO) = Format_Machine(.sDohNo)
      pData(COL_EQUIP_RENT.RENT_ORG) = Format_Org(.sOwnOrgCode) & " " & .sOwnOrgName
      pData(COL_EQUIP_RENT.CON_EFF_DATE) = .sConEndDate
      pData(COL_EQUIP_RENT.CON_END_DATE) = .sConEndDate
      pData(COL_EQUIP_RENT.RENT_TIME) = .sRentTime
      pData(COL_EQUIP_RENT.RENT_RATE) = .sRentRate
      pData(COL_EQUIP_RENT.OT_RATE) = .sOTRate
      pData(COL_EQUIP_RENT.DRIVE_AMT) = .sDriveRate
      pData(COL_EQUIP_RENT.SUM_RENT) = .sSumRent
      pData(COL_EQUIP_RENT.EQ_TYPE_CODE) = .sEqTypeCode
      pData(COL_EQUIP_RENT.RENT_GROUP_CODE) = .sRentGroupCode
      pData(COL_EQUIP_RENT.RENT_GROUP_NAME) = .sRentGroupName
      pData(COL_EQUIP_RENT.DOH_ID) = .sDohId
      pData(COL_EQUIP_RENT.EQ_DOH_NO) = .sEqDohNo
      m_arrGather.Add pData
      End With
   Next i
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CopyDataToGatherArray")
   Err.Raise gErrhandler.LastErrNo, "CopyDataToGatherArray", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdjInstalNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   Dim InstalNo As String
   
   Load frmEMSS201_2
   frmEMSS201_2.txtInstalType.Text = cboInstalType.Text
   frmEMSS201_2.txtInstalType.tag = m_EquipRent.sRentId
   frmEMSS201_2.chkAdjInstalNo(0).Caption = chkAdjInstalNo(0).Caption
   frmEMSS201_2.chkAdjInstalNo(1).Caption = chkAdjInstalNo(1).Caption
   frmEMSS201_2.chkAdjInstalNo(0).value = chkAdjInstalNo(0).value
   frmEMSS201_2.chkAdjInstalNo(1).value = chkAdjInstalNo(1).value
   
   
   For i = 1 To m_arrInstal.ItemCount - 1
      If m_arrInstal(i, CONST_INSTAL_CAL_INSTAL_RENT_ID) = "" Then
         InstalNo = i
         Exit For
      End If
   Next i
   
   If InstalNo = "" Then
      Call GetResMsg(0, "ไม่สามารถแก้ไขวันที่เก็บค่าเช่าได้ เนื่องจากมีการคำนวณค่าเช่าครบทุกงวดแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cmdAdjInstalNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   frmEMSS201_2.txtAdjInstalNo.Text = InstalNo
   frmEMSS201_2.show vbModal
   
   If frmEMSS201_2.pCancel Then GoTo BEFORE_EXIT
   
   Dim pEquipRent As tEquipRentInfo
   If Not E2_GetEquipRent(txtDocNo.Text, RENT_TYPE_R, pEquipRent) Then
      GoTo BEFORE_EXIT
   End If

   If Not E2_GetEquipInstalRent(pEquipRent.sRentId, pEquipRent) Then
      GoTo BEFORE_EXIT
   End If
   Call FillEquipRent(pEquipRent, bFillDocNo:=True)
   Call SetMode(Initial)
   mLock.UnlockUI
   txtDocNo.SetFocus


   
BEFORE_EXIT:
   Unload frmEMSS201_2
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Unload frmEMSS201_2
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdjInstalNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentOld_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim msgRendOld As String
msgRendOld = "ต้องการดูข้อมูลสัญญาเช่าเดิม"
If MsgBox(msgRendOld, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
End If
Dim sDocNo As String
sDocNo = Trim$(txtDocNo.Text)
Dim pEquipRent As tEquipRentInfo
   If Not E2_GetEquipRentOld(sDocNo, RENT_TYPE_R, pEquipRent, True) Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         Exit Sub
   End If
   dataOld = True
   
   stbDetail.Visible = False
   stbDetailOld.Visible = True
   If fraTab(1).Visible Then
      stbDetailOld.Selected(1) = True
      stbDetailOld_Click (1)
   Else
      stbDetailOld.Selected(0) = True
      stbDetailOld_Click (0)
   End If
   Call FillEquipRent(pEquipRent, bFillDocNo:=True)
   mLock.UnlockUI
   txtDocNo.SetFocus
   
   cmdAct(0).Visible = False
   cmdAct(1).Visible = False
   cmdAct(2).Visible = False
   cmdAct(3).Visible = False
   cmdDocNo.Enabled = False
   cmdAct(4).Visible = False
   cmdAct(5).Visible = False
   cmdAct(6).Visible = False
   
   cmdDate(0).Enabled = False
   cmdDate(1).Enabled = False
   cmdDate(2).Enabled = False
   cmdDate(3).Enabled = False
   cmdDate(4).Enabled = False

   cmdEquipSave.Visible = False
   cmdEquipCancel.Visible = False
   cmdEquipAct(0).Visible = False
   cmdEquipAct(1).Visible = False
   cmdEquipAct(2).Visible = False
   cmdEquipAct(3).Visible = False
   
   txtDocNo.Enabled = False
   cboRenterType.Enabled = False
   mskDate(0).Enabled = False
   cmdRentOld.Enabled = False
   DisabledControl cboRentMoneyType
   txtRentMoneyName.Enabled = False
   cmdAdjInstalNo.Enabled = False
   
   
   
   cmdExit.Caption = "กลับ"
   
      If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
                  
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentOld_Click")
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
   
   bFormLoad = False
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAct(0).tag = "ADD"
   cmdAct(1).tag = "EDIT"
   cmdAct(2).tag = "DELETE"
   cmdAct(3).tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdAct(4).tag = "PRINT"
   cmdAct(5).tag = "APPROVE"
   cmdAct(6).tag = "CANCEL"
   cmdDiscount.tag = "DISCOUNT"
   cmdBail.tag = "BAIL"
   cmdAdjInstalNo.tag = "ADJUST_INSTAL_NO"
   
   Call InitForm_Style(Me, True, True, True)

   fraTab(0).BackColor = COLOR_TAB_PANEL
   fraTab(1).BackColor = COLOR_TAB_PANEL
   fraTab(2).BackColor = COLOR_TAB_PANEL
   fraEquipDetail.BackColor = COLOR_TAB_PANEL
   fraSign.BackColor = COLOR_TAB_PANEL
   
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
   stbDetail.AddMenu "รายละเอียดสัญญา"
   stbDetail.AddMenu "รายละเอียดงวดการเก็บค่าเช่า"
   stbDetail.ShowMenu
   stbDetail.Selected(0) = True
   
   stbDetailOld.AddMenu "เครื่องจักรกล"
   stbDetailOld.AddMenu "รายละเอียดสัญญา"
   stbDetailOld.ShowMenu
   stbDetailOld.Selected(0) = True
   stbDetailOld.Visible = False
   
   'Init Grid
   Call InitGrdEquip
   Call InitGrdInstal
   Call InitGrdInstalDetail
   
   If Not E2_LstWorkType(m_aWorkType, m_nWorkType) Then GoTo BEFORE_EXIT
   If Not E2_GetVat(m_sVatRate) Then GoTo BEFORE_EXIT
   If Not E2_GetPersonEquipRent(RENT_TYPE_R, m_sSignRenterName, m_sSignRenterPos, m_sSignLessorName, m_sSignLessorPos) Then GoTo BEFORE_EXIT
  
   'Init Combo
   initCombo
   
   cboSignLessorName.Clone = gCboOfficer
   cboSignLessorName.LockLevel = cbsOffice
   
   If mDocNo <> "" Then
      m_bReadOnly = True
      txtDocNo.Text = mDocNo
      Dim pEquipRent As tEquipRentInfo
      If Not E2_GetEquipRent(mDocNo, RENT_TYPE_R, pEquipRent) Then
         GoTo BEFORE_EXIT
      End If
      If Not E2_GetEquipInstalRent(pEquipRent.sRentId, pEquipRent) Then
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
         cmdAdjInstalNo.Enabled = False
         txtDocNo.Locked = True
         
      End If
   End If
   bFormLoad = True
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
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ระยะเวลาเช่า", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "อัตราค่าเช่า", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "อัตราค่าเช่าเกินเวลา", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าพนักงานขับ/ควบคุม", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "รวมทั้งหมด", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ประเภทงาน", 2, jgexAlignCenter)
   
   nTotalWidth = 30
   
   Call CrateGrid(grdEquip, aColumn, nTotalWidth)
   
   Set m_arrGather = New CgrdArray
   Call m_arrGather.init(COL_EQUIP_RENT.count)
   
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
   grdEquip.Columns(9).Width = 1770
   grdEquip.Columns(10).Width = 1545
   grdEquip.Columns(11).Width = 1000  '1290
   
   m_grdEquip.AutoSortColumn = False
   m_grdEquip.NotColumnResize = True
   grdEquip.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdEquip")
   Err.Raise gErrhandler.LastErrNo, "InitGrdEquip", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdInstal()
On Error GoTo ErrHandle
Dim aColumn() As GXColumn
Dim nColumn As Long
Dim nTotalWidth As Long
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdInstal, False, True, True)
   
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "จำนวนวัน", 4, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "งวดเก็บเงิน จากวันที่", 4, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ถึงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "วันที่เก็บเงินตามงวด", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าเช่าตามงวด", 3, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าเช่าที่ทำงานเกินเวลา", 3, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าเช่าที่ใช้จริง", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าปรับ", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "SUM", 2, jgexAlignRight, , , False)
   nTotalWidth = 27
   
   Call CrateGrid(grdInstal, aColumn, nTotalWidth)
   
   Set m_arrInstal = New CgrdArray
   Call m_arrInstal.init(CONST_INSTAL_COL_COUNT)
   
   Set m_grdInstal = New CGridEX
   Call m_grdInstal.InitObject(grdInstal, m_arrInstal, , False)
   
   grdInstal.Columns(1).Width = 710
   grdInstal.Columns(2).Width = 1035
   grdInstal.Columns(3).Width = 1695
   grdInstal.Columns(4).Width = 1510
   grdInstal.Columns(5).Width = 1595
   grdInstal.Columns(6).Width = 1580
   grdInstal.Columns(7).Width = 1750
   grdInstal.Columns(8).Width = 1555
   grdInstal.Columns(9).Width = 1030
   
   m_grdInstal.AutoSortColumn = False
   m_grdInstal.NotColumnResize = True
   
   Set fmtCon = grdInstal.FmtConditions.Add(CONST_INSTAL_SUM_INSTALL + 1, jgexEqual, "Y")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True


   grdInstal.FormatStyles.Add ("summ")
   grdInstal.FormatStyles(8).BackColor = &HC0FFFF
   grdInstal.FormatStyles(8).TextAlignment = jgexAlignCenter
   grdInstal.FormatStyles(8).ForeColor = &HFF&
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdInstal")
   Err.Raise gErrhandler.LastErrNo, "InitGrdInstal", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdInstalDetail()
On Error GoTo ErrHandle
Dim aColumn() As GXColumn
Dim nColumn As Long
Dim nTotalWidth As Long
Dim fmtCon As JSFmtCondition
Dim fmtCon2 As JSFmtCondition

   Call Grid_Init_Default(grdInstalDetail, False, True, True)
   
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ประเภทค่าเช่า", 4, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าเช่า จำนวน", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "คิดค่าเช่าจากวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ถึงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าเช่าที่ทำงานเกินเวลา", 3, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าเช่าที่ใช้จริง", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "ค่าปรับ", 2, jgexAlignRight)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "SUM_INSTALL", 2, jgexAlignRight, , , False)
   Call AddGridColumn(aColumn, nColumn, jgexText, jgexEditNone, "SUM_TOTAL", 2, jgexAlignRight, , , False)
   nTotalWidth = 24
   
   Call CrateGrid(grdInstalDetail, aColumn, nTotalWidth)
   
   Set m_arrInstalDetail = New CgrdArray
   Call m_arrInstalDetail.init(CONST_INSTAL_D_COL_COUNT)
   
   Set m_grdInstalDetail = New CGridEX
   Call m_grdInstalDetail.InitObject(grdInstalDetail, m_arrInstalDetail, , False)
   
   grdInstalDetail.Columns(1).Width = 1200
   grdInstalDetail.Columns(2).Width = 1730
   grdInstalDetail.Columns(3).Width = 1200 '1500   'ประเภทค่าเช่า
   grdInstalDetail.Columns(4).Width = 1400 '1605   'ค่าเช่า จำนวน
   grdInstalDetail.Columns(5).Width = 1605
   grdInstalDetail.Columns(6).Width = 1200 '1605   'ถึงวันที่
   grdInstalDetail.Columns(7).Width = 1750
   grdInstalDetail.Columns(8).Width = 1470
   grdInstalDetail.Columns(9).Width = 1030
   
   m_grdInstalDetail.AutoSortColumn = False
   m_grdInstalDetail.NotColumnResize = True
   
   
   Set fmtCon = grdInstalDetail.FmtConditions.Add(CONST_INSTAL_D_SUM_INSTALL + 1, jgexEqual, "Y")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True

   
   Set fmtCon2 = grdInstalDetail.FmtConditions.Add(CONST_INSTAL_D_SUM_TOTAL + 1, jgexEqual, "Y")
   fmtCon2.FormatStyle.BackColor = &HC1D7B0
   fmtCon2.FormatStyle.FontBold = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdInstalDetail")
   Err.Raise gErrhandler.LastErrNo, "InitGrdInstalDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrdEquip()
   m_arrEquip.Clear
   Call RebindGrdEquip
End Sub
Private Sub RebindGrdEquip()
   m_grdEquip.Rebind
End Sub

Private Sub UpdateGrdEquip(ByVal Index As Long, ByRef pEquipInfo As tEquipInfo, Optional bFillDate As Boolean = True)
   Index = Index + 1
   
   m_arrEquip(Index, CONST_EQUIP_RENT_GROUP) = pEquipInfo.sEqTypeCode & "-" & pEquipInfo.sRentGroupCode & " " & pEquipInfo.sRentGroupName
   m_arrEquip(Index, CONST_EQUIP_DOH_NO) = Format_Machine(pEquipInfo.sDohNo)
   m_arrEquip(Index, CONST_EQUIP_RENT_ORG) = Format_Org(pEquipInfo.sOwnOrgCode) & " " & pEquipInfo.sOwnOrgName
   If bFillDate Then
      m_arrEquip(Index, CONST_EQUIP_CON_EFF_DATE) = pEquipInfo.sConEffDate
      m_arrEquip(Index, CONST_EQUIP_CON_END_DATE) = pEquipInfo.sConEndDate
   End If
   m_arrEquip(Index, CONST_EQUIP_RENT_TIME) = ""
   If bFillDate Then
      Select Case pEquipInfo.sRentTypeCode
         Case EQUIP_RENT_TYPE_MONTHLY, EQUIP_RENT_TYPE_YEARLY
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
   End If
   m_arrEquip(Index, CONST_EQUIP_RENT_RATE) = FormatMoney(pEquipInfo.sRentRate)
   m_arrEquip(Index, CONST_EQUIP_OT_RATE) = FormatMoney(pEquipInfo.sOTRate)
   
   If pEquipInfo.bDriveFlag Then
      m_arrEquip(Index, CONST_EQUIP_DRIVE_AMT) = FormatMoney(pEquipInfo.sDriveAmt)
   Else
      m_arrEquip(Index, CONST_EQUIP_DRIVE_AMT) = "-"
   End If
   m_arrEquip(Index, CONST_EQUIP_SUM_RENT) = FormatMoney(pEquipInfo.sSumRent)
   m_arrEquip(Index, CONST_EQUIP_WORK_TYPE) = pEquipInfo.sWorkTypeCode
End Sub

Private Sub AddGrdEquip(ByRef pEquipInfo As tEquipInfo, Optional bFillDate As Boolean = True)
Dim arr(0 To CONST_EQUIP_COL_COUNT - 1)
   Call m_arrEquip.Add(arr)
   Call UpdateGrdEquip(m_arrEquip.ItemCount - 1, pEquipInfo, bFillDate)
End Sub






Private Sub initCombo()
On Error GoTo BEFORE_EXIT
Dim i As Long

   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.listIndex = 0

   cboEquipRentType.Clear
   cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_YEARLY)
   cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_MONTHLY)
   cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_WEEKLY)
   cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_DAILY)
   'Cancel HOURLY and Use HOURLY as OT Rate (31/7/2017)
   'cboEquipRentType.AddItem GetEquipRentTypeName(EQUIP_RENT_TYPE_HOURLY)

   cboRentMoneyType.Clear
   cboRentMoneyType.AddItem ""
   cboRentMoneyType.AddItem "ส่วนกลาง"
   cboRentMoneyType.AddItem "คลังจังหวัด"

   cboInstalType.Clear
   cboInstalType.AddItem ""
   cboInstalType.AddItem "เก็บครั้งเดียวเมื่อครบสัญญาเช่า"
   cboInstalType.AddItem "เก็บราย 15 วัน"
   cboInstalType.AddItem "เก็บรายเดือน"
   
   cboEquipWorkType.Clear
   txtEquipWorkTypeName.Text = ""
   
   If cboRenterType.Text <> RENTER_TYPE_DESC_A Then
      For i = 0 To m_nWorkType - 1
         cboEquipWorkType.AddItem m_aWorkType(i).sWorkTypeCode
      Next
   Else
      For i = 0 To m_nWorkType - 1
         If m_aWorkType(i).sWorkTypeCode = "W" Or m_aWorkType(i).sWorkTypeCode = "C" Or m_aWorkType(i).sWorkTypeCode = "V" Then
            cboEquipWorkType.AddItem m_aWorkType(i).sWorkTypeCode
         End If
      Next
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdInstalDetail")
   Err.Raise gErrhandler.LastErrNo, "InitGrdInstalDetail", gErrhandler.LastErrMsg
End Sub

Private Function GetCboRenterTypeCode() As String
   Select Case cboRenterType.listIndex
      Case 0: GetCboRenterTypeCode = RENTER_TYPE_CODE_A
      Case 1: GetCboRenterTypeCode = RENTER_TYPE_CODE_B
      Case 2: GetCboRenterTypeCode = RENTER_TYPE_CODE_C
      Case 3: GetCboRenterTypeCode = RENTER_TYPE_CODE_D
   End Select
End Function
Private Sub SetCboRenterType(ByVal sRenterType As String)
Dim k As Long
   k = -1
   Select Case sRenterType
      Case RENTER_TYPE_CODE_A: k = 0
      Case RENTER_TYPE_CODE_B: k = 1
      Case RENTER_TYPE_CODE_C: k = 2
      Case RENTER_TYPE_CODE_D: k = 3
   End Select
   cboRenterType.listIndex = k
End Sub

Private Function GetFlagRateDoh(ByVal sRenterType As String) As String
   If sRenterType = RENTER_TYPE_CODE_A Then
      GetFlagRateDoh = FLAG_RATE_DOH_I
   Else
      GetFlagRateDoh = FLAG_RATE_DOH_O
   End If
End Function

Private Function GetFlagForDohOrg(ByVal sRenterType As String) As String
   If sRenterType = RENTER_TYPE_CODE_A Then
      GetFlagForDohOrg = FLAG_FOR_DOH_ORG_Y
   Else
      GetFlagForDohOrg = FLAG_FOR_DOH_ORG_N
   End If
End Function

Private Function GetFlagConsign(ByVal sRenterType As String) As String
   If sRenterType = RENTER_TYPE_CODE_A Then
      GetFlagConsign = FLAG_CONSIGN_Y
   Else
      GetFlagConsign = FLAG_CONSIGN_N
   End If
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
   Dim listIndex As Integer
   
   Select Case sRentTypeCode
      Case EQUIP_RENT_TYPE_YEARLY: listIndex = 0
      Case EQUIP_RENT_TYPE_MONTHLY: listIndex = 1
      Case EQUIP_RENT_TYPE_WEEKLY: listIndex = 2
      Case EQUIP_RENT_TYPE_DAILY: listIndex = 3
      Case EQUIP_RENT_TYPE_HOURLY: listIndex = 4
      Case Else
         listIndex = -1
   End Select
   
   If listIndex <= cboEquipRentType.ListCount - 1 Then
      cboEquipRentType.listIndex = listIndex
   Else
      cboEquipRentType.listIndex = -1
   End If
   
End Sub

Private Function GetCboEquipWorkTypeCode() As String
   GetCboEquipWorkTypeCode = cboEquipWorkType.Text
End Function

Private Sub SetCboEquipWorkTypeCode(ByVal sWorkTypeCode As String)
Dim i As Long
Dim k As Long
   k = -1
   For i = 0 To cboEquipWorkType.ListCount - 1
      If cboEquipWorkType.List(i) = sWorkTypeCode Then
         k = i
         Exit For
      End If
   Next
   cboEquipWorkType.listIndex = k
End Sub

Private Function GetCboRentMoneyType() As String
   Select Case cboRentMoneyType.listIndex
      Case 1: GetCboRentMoneyType = RENT_MONEY_TYPE_C
      Case 2: GetCboRentMoneyType = RENT_MONEY_TYPE_P
   End Select
End Function
Private Sub SetCboRentMoneyType(ByVal sMoneyType As String)
   Select Case sMoneyType
      Case RENT_MONEY_TYPE_C: cboRentMoneyType.listIndex = 1
      Case RENT_MONEY_TYPE_P: cboRentMoneyType.listIndex = 2
      Case Else: cboRentMoneyType.listIndex = 0
   End Select
End Sub

Private Function GetCboInstalType() As String
   Select Case cboInstalType.listIndex
      Case 1: GetCboInstalType = INSTAL_TYPE_1
      Case 2: GetCboInstalType = INSTAL_TYPE_2
      Case 3: GetCboInstalType = INSTAL_TYPE_3
   End Select
End Function
Private Function SetCboInstalType(ByVal sInstalType As String) As String
   Select Case sInstalType
      Case INSTAL_TYPE_1: cboInstalType.listIndex = 1
      Case INSTAL_TYPE_2: cboInstalType.listIndex = 2
      Case INSTAL_TYPE_3: cboInstalType.listIndex = 3
      Case Else: cboInstalType.listIndex = 0
   End Select
End Function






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
Dim sRenterType As String

If m_EquipRent.sCanCelFlag = CANCEL_FLAG_Y Then
   cmdRentOld.Visible = True
Else
   cmdRentOld.Visible = False
End If

   mMode = pMode
   Select Case pMode
   Case Enum_ScrMode.Add, Enum_ScrMode.edit
      EnabledControl txtDocNo
      cmdDocNo.Enabled = False: cmdAct(3).Enabled = False
      EnabledControl mskDate(CONST_MSK_DOC_DATE)
      EnabledControl cmdDate(CONST_MSK_DOC_DATE)
      EnabledControl cboRenterType
      EnabledControl txtRenterCode
      EnabledControl cmdRenterCode
      DisabledControl chkApprFlag(0)
      DisabledControl chkApprFlag(1)
      sRenterType = GetCboRenterTypeCode
      If sRenterType = "" Then
         sRenterType = RENTER_TYPE_CODE_A
         Call SetCboRenterType(sRenterType)
         m_EquipRent.sRenterType = sRenterType
      End If
      Call OnCboRenterTypeChanged      'Enabled/Disabled cboRentMoneyType and txtRentMoneyName
      If mMode = edit Then
         Call SetCboEquipWorkTypeCode(m_EquipRent.aEquip(grdEquip.row - 1).sWorkTypeCode)
      End If
      EnabledControl txtRemark
      EnabledControl cboInstalType, m_EquipRent.sGatherFlag <> "Y"
      EnabledControl chkDiscountFlag, cBoolTag(cmdDiscount.tag)
      Call OnChkDiscountFlagChanged    'Enabled/Disabled txtDiscountPercent and txtDiscountAmt
      EnabledControl chkBailFlag, cBoolTag(cmdBail.tag)
      Call OnChkBailFlagChanged        'Enabled/Disabled txtBailPercent and txtBailAmt
      
      EnabledControl txtSignRenterName
      EnabledControl txtSignRenterPos
      EnabledControl mskDate(CONST_MSK_SIGN_RENTER_DATE)
      EnabledControl cmdDate(CONST_MSK_SIGN_RENTER_DATE)
      
      EnabledControl cboSignLessorName
      EnabledControl txtSignLessorPos
      EnabledControl mskDate(CONST_MSK_SIGN_LESSOR_DATE)
      EnabledControl cmdDate(CONST_MSK_SIGN_LESSOR_DATE)
      EnabledControl chkGather
      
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
      
      If Enum_ScrMode.Add = pMode Then
         cmdAct(0).Visible = True
         cmdAct(0).Enabled = False
         chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbChecked
      Else
         cmdAct(1).Visible = True
         cmdAct(1).Enabled = False
      End If
      cmdAdjInstalNo.Enabled = False
      Call OnInstalTypeChange
      Call SetSubMode(Initial)
   
   Case Enum_ScrMode.Accept
      DisabledControl txtDocNo
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag): cmdAct(3).Enabled = cBoolTag(cmdAct(3).tag)
      DisabledControl mskDate(CONST_MSK_DOC_DATE)
      DisabledControl cmdDate(CONST_MSK_DOC_DATE)
      DisabledControl cboRenterType
      DisabledControl txtRenterCode
      DisabledControl cmdRenterCode
      
      chkApprFlag(0).value = vbUnchecked
      chkApprFlag(1).value = vbUnchecked
      chkApprFlag(0).Visible = True
      chkApprFlag(1).Visible = True
      EnabledControl chkApprFlag(0)
      EnabledControl chkApprFlag(1)
      
      DisabledControl chkGather
      DisabledControl txtRemark
      DisabledControl cboRentMoneyType
      DisabledControl txtRentMoneyName
      DisabledControl cboInstalType
      DisabledControl chkDiscountFlag
      DisabledControl txtDiscountPercent
      DisabledControl txtDiscountAmt
      DisabledControl chkBailFlag
      DisabledControl txtBailPercent
      DisabledControl txtBailAmt
      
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
      cmdAdjInstalNo.Enabled = False
      Call OnInstalTypeChange
   Case Else
      EnabledControl txtDocNo
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag): cmdAct(3).Enabled = cBoolTag(cmdAct(3).tag)
      DisabledControl mskDate(CONST_MSK_DOC_DATE)
      DisabledControl cmdDate(CONST_MSK_DOC_DATE)
      DisabledControl cboRenterType
      DisabledControl txtRenterCode
      DisabledControl cmdRenterCode
      DisabledControl chkApprFlag(0)
      DisabledControl chkApprFlag(1)
      DisabledControl chkGather
      DisabledControl txtRemark
      DisabledControl cboRentMoneyType
      DisabledControl txtRentMoneyName
      DisabledControl cboInstalType
      DisabledControl chkDiscountFlag
      DisabledControl txtDiscountPercent
      DisabledControl txtDiscountAmt
      DisabledControl chkBailFlag
      DisabledControl txtBailPercent
      DisabledControl txtBailAmt
      
      DisabledControl txtSignRenterName
      DisabledControl txtSignRenterPos
      DisabledControl mskDate(CONST_MSK_SIGN_RENTER_DATE)
      DisabledControl cmdDate(CONST_MSK_SIGN_RENTER_DATE)
      
      DisabledControl cboSignLessorName
      DisabledControl txtSignLessorPos
      DisabledControl mskDate(CONST_MSK_SIGN_LESSOR_DATE)
      DisabledControl cmdDate(CONST_MSK_SIGN_LESSOR_DATE)
   
      cmdAct(0).Enabled = cBoolTag(cmdAct(0).tag)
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
      cmdAdjInstalNo.Enabled = False
      If Len(m_EquipRent.sRentId) Then
         Select Case m_EquipRent.sFlagAppr
            Case FLAG_APPR_O
               cmdAct(1).Enabled = cBoolTag(cmdAct(1).tag)
               cmdAct(2).Enabled = cBoolTag(cmdAct(2).tag)
               cmdAct(5).Enabled = cBoolTag(cmdAct(5).tag)
               cmdAct(1).Visible = True
               cmdAct(2).Visible = True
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
         cmdAct(4).Visible = True
         
         If m_EquipRent.sFlagAppr = FLAG_APPR_Y Then
            cmdAdjInstalNo.Enabled = cBoolTag(cmdAdjInstalNo.tag)
         End If
      Else
         cmdAct(0).Enabled = cBoolTag(cmdAct(0).tag)
         cmdAct(1).Enabled = False
         cmdAct(2).Enabled = False
         cmdAct(4).Enabled = False
         cmdAct(5).Enabled = False
         
         cmdAct(0).Visible = True
         cmdAct(1).Visible = False
         cmdAct(2).Visible = False
         cmdAct(4).Visible = False
         cmdAct(5).Visible = False
         
      End If
      Call OnInstalTypeChange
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


Private Sub FillEquipRent(ByRef pEquipRent As tEquipRentInfo, Optional ByVal bFillDocNo As Boolean = True, Optional ByVal bFillGridOnly As Boolean = False)
Call LockFilling
On Error GoTo ErrHandle
Dim arr() As String
Dim i As Long
Dim sum(0 To 3) As Double
Dim sumTotal(0 To 3) As Double
Dim tmpInstallNO As String

   If Not bFillGridOnly Then
      m_EquipRent = pEquipRent
   End If
   
   If bFillDocNo Then
      txtDocNo.Text = pEquipRent.sDocNo
   End If
   
   If bFillGridOnly Then
      GoTo FILL_GRID
   End If
   
   mskDate(CONST_MSK_DOC_DATE).Text = Nvl(ThaiDate(pEquipRent.sDocDate), gConstMskDate)
   Call SetCboRenterType(pEquipRent.sRenterType)
   txtRenterCode.Text = pEquipRent.sRenterCode
   txtRenterName.Text = pEquipRent.sRenterTitleName & " " & pEquipRent.sRenterFirstName & " " & pEquipRent.sRenterLastName
   txtRentOrgCode.Text = Format_Org(pEquipRent.sRentOrgCode, True)
   txtRentOrgName.Text = pEquipRent.sRentOrgName
   
   chkGather.value = IIf(pEquipRent.sGatherFlag = "Y", vbChecked, vbUnchecked)
   txtBudgetYear.Text = pEquipRent.sBudgetYear
   txtSetQuantity.Text = pEquipRent.sSetQuanity

   Select Case pEquipRent.sFlagAppr
      Case FLAG_APPR_N, FLAG_APPR_Y
         If pEquipRent.sFlagAppr = FLAG_APPR_Y Then
            chkApprFlag(0).value = vbChecked
            chkApprFlag(1).value = vbUnchecked
         Else
            chkApprFlag(0).value = vbUnchecked
            chkApprFlag(1).value = vbChecked
         End If
         txtApprOrgName.Text = pEquipRent.sApprOrgName
         
         chkApprFlag(0).Visible = True
         chkApprFlag(1).Visible = True
         
         If pEquipRent.sApprOrgName <> "" Then txtApprOrgName.Visible = True: lblApprOrgName.Visible = True
      
      Case Else
         chkApprFlag(0).Visible = False
         chkApprFlag(1).Visible = False
         lblApprOrgName.Visible = False
         txtApprOrgName.Visible = False
   End Select
   
   If pEquipRent.sGatherFlag = "Y" Then
      chkGather.value = vbChecked
      txtBudgetYear.Text = pEquipRent.sBudgetYear
      txtSetQuantity.Text = pEquipRent.sSetQuanity
   Else
      chkGather.value = vbUnchecked
      txtBudgetYear.Text = ""
      txtSetQuantity.Text = ""
   End If
   
   txtCreateUser.Text = pEquipRent.sCreateUser
   txtCreateDate.Text = ThaiDate(pEquipRent.sCreateDateTime)
   txtUpdateUser.Text = pEquipRent.sUpdateUser
   txtUpdateDate.Text = ThaiDate(pEquipRent.sUpdateDateTime)
   
   '=== Tab1 ===
   
   m_arrEquip.Clear
FILL_GRID:
   For i = 0 To pEquipRent.nEquip - 1
      Call AddGrdEquip(pEquipRent.aEquip(i), Not bFillGridOnly)
   Next
   Call RebindGrdEquip
   Call OnGrdEquipRowChanged
   
   If bFillGridOnly Then
      GoTo BEFORE_EXIT
   End If
   
   '=== Tab2 ===
   txtRemark.Text = pEquipRent.sREMARK
   Call SetCboRentMoneyType(pEquipRent.sRentMoneyType)
   txtRentMoneyName.Text = pEquipRent.sRentMoneyName
   Call SetCboInstalType(pEquipRent.sInstalType)
   If val(pEquipRent.sRentKeepDay) <> 0 Then
      chkAdjInstalNo(ADJ_INSTAL_YES).value = vbChecked
      chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbUnchecked
   ElseIf pEquipRent.sRentKeepDay <> "" Then
      chkAdjInstalNo(ADJ_INSTAL_YES).value = vbUnchecked
      chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbChecked
   Else
      chkAdjInstalNo(ADJ_INSTAL_YES).value = vbUnchecked
      chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbUnchecked
   End If
   txtTotalRentAmt.Text = FormatMoney(pEquipRent.sRentAmt)
   txtTotalDriveAmt.Text = FormatMoney(pEquipRent.sDriveAmt)
   txtTotalSumRent.Text = FormatMoney(pEquipRent.sSumRentDriveAmt)
   
   chkDiscountFlag.value = vbUnchecked
   txtDiscountPercent.Text = ""
    txtDiscountAmt.Text = ""
   txtAmtAfterDiscount.Text = ""
   If pEquipRent.bDiscountFlag Then
      chkDiscountFlag.value = vbChecked
      txtDiscountAmt.Text = Format_Number(pEquipRent.sDiscountAmt)
      txtDiscountPercent.Text = ""
      If Trim$(txtDiscountPercent.Text) <> "" Then
         If val(RoundMoney(txtDiscountPercent.Text)) = 0 Then
            If val(RoundMoney(txtDiscountAmt.Text)) > 0 Then
               txtDiscountPercent.Text = ""
            End If
         End If
      End If
   End If
   If Len(pEquipRent.sSumRentDriveAmt) > 0 Then
      txtAmtAfterDiscount.Text = FormatMoney(RoundMoney(CDbl(UnFormat_Number(pEquipRent.sSumRentDriveAmt)) - CDbl(UnFormat_Number(pEquipRent.sDiscountAmt))))
   End If
   
   txtVatPercent.Text = FormatPercent(pEquipRent.sVatPercent)
   txtNetRentAmt.Text = FormatMoney(pEquipRent.sNetRentAmt)
   
   chkBailFlag.value = vbUnchecked
   txtBailPercent.Text = ""
   txtBailAmt.Text = ""
   If pEquipRent.bBailFlag Then
      chkBailFlag.value = vbChecked
      txtBailPercent.Text = ""
      txtBailAmt.Text = FormatInputMoney(pEquipRent.sBailAmt)
   End If
   
   If m_EquipRent.sCanCelFlag = CANCEL_FLAG_Y Then
      txtDiscountAmt.Text = ""
   End If
   
   txtSignRenterName.Text = pEquipRent.sSignRenterName
   txtSignRenterPos.Text = pEquipRent.sSignRenterPos
   mskDate(CONST_MSK_SIGN_RENTER_DATE).Text = Nvl(ThaiDate(pEquipRent.sSignRenterDate), gConstMskDate)
   
   cboSignLessorName.Text = pEquipRent.sSignLessorName
   txtSignLessorPos.Text = pEquipRent.sSignLessorPos
   mskDate(CONST_MSK_SIGN_LESSOR_DATE).Text = Nvl(ThaiDate(pEquipRent.sSignLessorDate), gConstMskDate)
   
   '=== Tab 3 ===
   ReDim arr(0 To CONST_INSTAL_COL_COUNT - 1)
   m_arrInstal.Clear
   
   sum(CONST_RENT_AMT) = 0
   sum(CONST_OT_AMT) = 0
   sum(CONST_CAL_AMT) = 0
   sum(CONST_FINE_AMT) = 0
   
   For i = 0 To pEquipRent.nInstal - 1
      arr(CONST_INSTAL_NO) = pEquipRent.aInstal(i).sNInstalNo
      arr(CONST_INSTAL_RENT_DAYS) = pEquipRent.aInstal(i).sNInstalRentDays
      arr(CONST_INSTAL_FROM_DATE) = ThaiShortDate(pEquipRent.aInstal(i).sNInstalFromDate)
      arr(CONST_INSTAL_TO_DATE) = ThaiShortDate(pEquipRent.aInstal(i).sNInstalToDate)
      arr(CONST_INSTAL_4) = ThaiShortDate(pEquipRent.aInstal(i).sNInstalInvDate)
      arr(CONST_INSTAL_5) = Format_Number(pEquipRent.aInstal(i).sNNetInstalRentAmt)
      arr(CONST_INSTAL_6) = Format_Number(pEquipRent.aInstal(i).sNCalOTAmt)
      arr(CONST_INSTAL_7) = Format_Number(pEquipRent.aInstal(i).sNCalInstalRentAmt)
      arr(CONST_INSTAL_8) = Format_Number(pEquipRent.aInstal(i).sNFineAmt)
      sum(CONST_RENT_AMT) = sum(CONST_RENT_AMT) + CDbl(Format_Number(pEquipRent.aInstal(i).sNNetInstalRentAmt, , False))
      sum(CONST_OT_AMT) = sum(CONST_OT_AMT) + CDbl(Format_Number(pEquipRent.aInstal(i).sNCalOTAmt, , False))
      sum(CONST_CAL_AMT) = sum(CONST_CAL_AMT) + CDbl(Format_Number(pEquipRent.aInstal(i).sNCalInstalRentAmt, , False))
      sum(CONST_FINE_AMT) = sum(CONST_FINE_AMT) + CDbl(Format_Number(pEquipRent.aInstal(i).sNFineAmt, , False))
      arr(CONST_INSTAL_CAL_INSTAL_RENT_ID) = pEquipRent.aInstal(i).sNCalInstalRentId
      Call m_arrInstal.Add(arr)
   Next
   If i > 0 Then
      ReDim arr(0 To CONST_INSTAL_COL_COUNT - 1)
      arr(CONST_INSTAL_NO) = "รวม"
      arr(CONST_INSTAL_5) = Format_Number(sum(CONST_RENT_AMT))
      arr(CONST_INSTAL_6) = Format_Number(sum(CONST_OT_AMT))
      arr(CONST_INSTAL_7) = Format_Number(sum(CONST_CAL_AMT))
      arr(CONST_INSTAL_8) = Format_Number(sum(CONST_FINE_AMT))
      arr(CONST_INSTAL_SUM_INSTALL) = "Y"
      Call m_arrInstal.Add(arr)
   End If
   m_grdInstal.Rebind
   
   ReDim arr(0 To CONST_INSTAL_D_COL_COUNT - 1)
   
   sum(CONST_OT_AMT) = 0
   sum(CONST_CAL_AMT) = 0
   sum(CONST_FINE_AMT) = 0
   
   sumTotal(CONST_OT_AMT) = 0
   sumTotal(CONST_CAL_AMT) = 0
   sumTotal(CONST_FINE_AMT) = 0
   
   m_arrInstalDetail.Clear
   For i = 0 To pEquipRent.nInstalD - 1
      If i = 0 Then tmpInstallNO = pEquipRent.aInstalD(0).sDInstalNo
      ReDim arr(0 To CONST_INSTAL_D_COL_COUNT - 1)
      If tmpInstallNO <> pEquipRent.aInstalD(i).sDInstalNo Then
         arr(CONST_INSTAL_D_NO) = "รวม งวดที่ " & tmpInstallNO
         arr(CONST_INSTAL_D_OT_AMT) = Format_Number(sum(CONST_OT_AMT))
         arr(CONST_INSTAL_D_7) = Format_Number(sum(CONST_CAL_AMT))
         arr(CONST_INSTAL_D_8) = Format_Number(sum(CONST_FINE_AMT))
         arr(CONST_INSTAL_D_SUM_INSTALL) = "Y"
         sumTotal(CONST_OT_AMT) = sumTotal(CONST_OT_AMT) + sum(CONST_OT_AMT)
         sumTotal(CONST_CAL_AMT) = sumTotal(CONST_CAL_AMT) + sum(CONST_CAL_AMT)
         sumTotal(CONST_FINE_AMT) = sumTotal(CONST_FINE_AMT) + sum(CONST_FINE_AMT)
         sum(CONST_OT_AMT) = 0
         sum(CONST_CAL_AMT) = 0
         sum(CONST_FINE_AMT) = 0
         tmpInstallNO = pEquipRent.aInstalD(i).sDInstalNo
         Call m_arrInstalDetail.Add(arr)
         ReDim arr(0 To CONST_INSTAL_D_COL_COUNT - 1)
      End If
      arr(CONST_INSTAL_D_DOH_NO) = Format_Machine(pEquipRent.aInstalD(i).sDDohNo)
      arr(CONST_INSTAL_D_NO) = pEquipRent.aInstalD(i).sDInstalNo
      arr(CONST_INSTAL_D_ID) = pEquipRent.aInstalD(i).sDInstalDId
      arr(CONST_INSTAL_D_DOH_ID) = pEquipRent.aInstalD(i).sDDohId
      arr(CONST_INSTAL_D_RENT_TYPE_CODE) = GetEquipRentTypeName(pEquipRent.aInstalD(i).sDRentTypeCode)
      arr(CONST_INSTAL_D_RENT_DAYS) = ""
      
      If pEquipRent.aInstalD(i).sDRentTypeCode <> "H" Then
         If val(pEquipRent.aInstalD(i).sDRentMonths) <> 0 Then arr(CONST_INSTAL_D_RENT_DAYS) = pEquipRent.aInstalD(i).sDRentMonths & " เดือน"
         
         If val(pEquipRent.aInstalD(i).sDRentWeeks) <> 0 Then arr(CONST_INSTAL_D_RENT_DAYS) = pEquipRent.aInstalD(i).sDRentWeeks & " สัปดาห์"
         
         If val(pEquipRent.aInstalD(i).sDRentDays) <> 0 Then arr(CONST_INSTAL_D_RENT_DAYS) = arr(CONST_INSTAL_D_RENT_DAYS) & pEquipRent.aInstalD(i).sDRentDays & " วัน"
      Else
         arr(CONST_INSTAL_D_RENT_DAYS) = pEquipRent.aInstalD(i).sDRentTimes & " ชั่วโมง"
      End If
      arr(CONST_INSTAL_D_OT_AMT) = Format_Number(pEquipRent.aInstalD(i).sDCalOTAmt)
      arr(CONST_INSTAL_D_7) = Format_Number(pEquipRent.aInstalD(i).sDRentAmt)
      arr(CONST_INSTAL_D_8) = Format_Number(pEquipRent.aInstalD(i).sDFineAmt)
      sum(CONST_OT_AMT) = sum(CONST_OT_AMT) + val(Format_Number(pEquipRent.aInstalD(i).sDCalOTAmt, , False))
      sum(CONST_CAL_AMT) = sum(CONST_CAL_AMT) + val(Format_Number(pEquipRent.aInstalD(i).sDRentAmt, , False))
      sum(CONST_FINE_AMT) = sum(CONST_FINE_AMT) + val(Format_Number(pEquipRent.aInstalD(i).sDFineAmt, , False))
      arr(CONST_INSTAL_D_RENT_FROM_DATE) = ThaiShortDate(pEquipRent.aInstalD(i).sDRentFromDate)
      arr(CONST_INSTAL_D_RENT_TO_DATE) = ThaiShortDate(pEquipRent.aInstalD(i).sDRentToDate)
      Call m_arrInstalDetail.Add(arr)
   Next
   If i <> 0 Then
      ReDim arr(0 To CONST_INSTAL_D_COL_COUNT - 1)
      
      arr(CONST_INSTAL_D_NO) = "รวม งวดที่ " & pEquipRent.aInstalD(i - 1).sDInstalNo
      arr(CONST_INSTAL_D_OT_AMT) = Format_Number(sum(CONST_OT_AMT))
      arr(CONST_INSTAL_D_7) = Format_Number(sum(CONST_CAL_AMT))
      arr(CONST_INSTAL_D_8) = Format_Number(sum(CONST_FINE_AMT))
      arr(CONST_INSTAL_D_SUM_INSTALL) = "Y"
      sumTotal(CONST_OT_AMT) = sumTotal(CONST_OT_AMT) + sum(CONST_OT_AMT)
      sumTotal(CONST_CAL_AMT) = sumTotal(CONST_CAL_AMT) + sum(CONST_CAL_AMT)
      sumTotal(CONST_FINE_AMT) = sumTotal(CONST_FINE_AMT) + sum(CONST_FINE_AMT)
      sum(CONST_OT_AMT) = 0
      sum(CONST_CAL_AMT) = 0
      sum(CONST_FINE_AMT) = 0
      Call m_arrInstalDetail.Add(arr)
      ReDim arr(0 To CONST_INSTAL_D_COL_COUNT - 1)
         
         
      arr(CONST_INSTAL_D_NO) = "รวม ทั้งหมด "
      arr(CONST_INSTAL_D_OT_AMT) = Format_Number(sumTotal(CONST_OT_AMT))
      arr(CONST_INSTAL_D_7) = Format_Number(sumTotal(CONST_CAL_AMT))
      arr(CONST_INSTAL_D_8) = Format_Number(sumTotal(CONST_FINE_AMT))
      arr(CONST_INSTAL_D_SUM_TOTAL) = "Y"
      Call m_arrInstalDetail.Add(arr)
   End If
   m_grdInstalDetail.Rebind
   Call OnReCalculateNetAmt
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "FillEquipRent")
   Err.Raise gErrhandler.LastErrNo, "FillEquipRent", gErrhandler.LastErrMsg
End Sub
Private Function InitEquipRentOrg(ByRef pEquipRent As tEquipRentInfo)
On Error GoTo ErrHandle

   pEquipRent.sRentOrgId = gUser.ORG_ID
   pEquipRent.sRentOrgCode = gUser.ORG_FULLCODE
   pEquipRent.sRentOrgName = gUser.ORG_NAME
   pEquipRent.sRentOrgIdParent = gUser.Parent_Org_ID
   pEquipRent.sSignRenterName = m_sSignRenterName
   pEquipRent.sSignRenterPos = m_sSignRenterPos
   pEquipRent.sSignLessorName = m_sSignLessorName
   pEquipRent.sSignLessorPos = m_sSignLessorPos
   
   If Trim$(txtRenterCode.Text) <> "" Then Call GetRenterCode
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitEquipRentOrg")
   Err.Raise gErrhandler.LastErrNo, "InitEquipRentOrg", gErrhandler.LastErrMsg
End Function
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
   m_arrGather.Clear
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearEquipRent")
   Err.Raise gErrhandler.LastErrNo, "ClearEquipRent", gErrhandler.LastErrMsg
End Sub




Private Sub SetSubMode(ByVal pSubMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim sRenterType As String

   mSubMode = pSubMode
   Select Case pSubMode
   Case Enum_ScrMode.Add, Enum_ScrMode.edit
      DisabledControl cboRenterType
      sRenterType = GetCboRenterTypeCode
   
      EnabledControl mskEquipDohNo
      EnabledControl cmdEquipDohNo
      EnabledControl cboEquipRentType
      EnabledControl mskDate(CONST_MSK_CON_EFF_DATE)
      EnabledControl cmdDate(CONST_MSK_CON_EFF_DATE)
      EnabledControl mskDate(CONST_MSK_CON_END_DATE)
      EnabledControl cmdDate(CONST_MSK_CON_END_DATE)
      
      If sRenterType = RENTER_TYPE_CODE_A Then
         EnabledControl cboEquipWorkType
      Else
         Call SetCboEquipWorkTypeCode("O")
         DisabledControl cboEquipWorkType
      End If
      
      EnabledControl txtEquipRentTime(0), (Len(txtEquipRentTime(0).tag) > 0)
      EnabledControl txtEquipRentTime(1), (Len(txtEquipRentTime(1).tag) > 0)
      
      If sRenterType = RENTER_TYPE_CODE_A Then
         mskEquipWorkOrg.Visible = True
         cmdEquipWorkOrg.Visible = True
         txtEquipWorkOrgName.Visible = True
         txtEquipWorkPlace.Visible = False
         EnabledControl mskEquipWorkOrg
         EnabledControl cmdEquipWorkOrg
      Else
         txtEquipWorkPlace.Visible = True
         mskEquipWorkOrg.Visible = False
         cmdEquipWorkOrg.Visible = False
         txtEquipWorkOrgName.Visible = False
         EnabledControl txtEquipWorkPlace
      End If
      
      EnabledControl chkEquipDriveFlag
      EnabledControl txtEquipTransport
      
      cmdEquipAct(0).Visible = False
      cmdEquipAct(1).Visible = False
      cmdEquipAct(2).Visible = False
      cmdEquipAct(3).Visible = False
      cmdEquipSave.Visible = True
      cmdEquipCancel.Visible = True
      
      DisabledControl grdEquip
      DisabledControl chkGather
   Case Else
      EnabledControl cboRenterType
      DisabledControl mskEquipDohNo
      DisabledControl cmdEquipDohNo
      DisabledControl cboEquipRentType
      DisabledControl mskDate(CONST_MSK_CON_EFF_DATE)
      DisabledControl cmdDate(CONST_MSK_CON_EFF_DATE)
      DisabledControl mskDate(CONST_MSK_CON_END_DATE)
      DisabledControl cmdDate(CONST_MSK_CON_END_DATE)
      DisabledControl cboEquipWorkType
      DisabledControl txtEquipRentTime(0)
      DisabledControl txtEquipRentTime(1)
      DisabledControl mskEquipWorkOrg
      DisabledControl cmdEquipWorkOrg
      DisabledControl txtEquipWorkPlace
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
            cmdEquipAct(0).Enabled = True
            If Len(m_tmpEquipInfo.sDohId) > 0 Then
               cmdEquipAct(2).Enabled = True
               cmdEquipAct(3).Enabled = True
            Else
               cmdEquipAct(2).Enabled = False
               cmdEquipAct(3).Enabled = False
            End If

            If val(chkGather.value) <> 0 Then
               If m_arrEquip.ItemCount > 0 Then
                  cmdEquipAct(1).Caption = "เพิ่ม/ลบรายการ"
               Else
                  cmdEquipAct(1).Caption = "เพิ่มรายการ"
               End If
            Else
               cmdEquipAct(1).Caption = "เพิ่มรายการ"
            End If

         Case Else
            cmdEquipAct(0).Enabled = False
            cmdEquipAct(1).Enabled = False
            cmdEquipAct(2).Enabled = False
            cmdEquipAct(3).Enabled = False
            cmdEquipRentDetail.Enabled = False
            cmdEquipSave.Visible = False
            Call ChkModecboRenterType
      End Select
      
      EnabledControl grdEquip
      If mMode = Add Or mMode = edit Then
         EnabledControl chkGather
      Else
         DisabledControl chkGather
      End If
      
      
      If val(chkGather.value) <> 0 Then
         cmdEquipAct(2).Enabled = False
         cmdEquipAct(3).Enabled = False
         cmdEquipAct(0).Enabled = False
      End If
      
   End Select
   
   If Len(m_tmpEquipInfo.sRentRate) > 0 Then
      cmdEquipRentDetail.Enabled = True
      cboRenterType.Enabled = False
   Else
      cmdEquipRentDetail.Enabled = False
      Call ChkModecboRenterType
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubMode")
   Err.Raise gErrhandler.LastErrNo, "SetSubMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearEquipInfo()
On Error GoTo ErrHandle
Dim pEmptyEquipInfo As tEquipInfo
   Call FillEquipInfo(pEmptyEquipInfo)
'   chkGather.value = vbUnchecked
'   txtBudgetYear.Text = ""
'   txtSetQuantity.Text = ""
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
Dim sRenterTypeCode As String
   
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

   txtEquipOrgCode.Text = Format_Org(pEquipInfo.sOwnOrgCode, True)
   txtEquipOrgName.Text = pEquipInfo.sOwnOrgName
   Call SetCboEquipRentTypeCode(pEquipInfo.sRentTypeCode)
   mskDate(CONST_MSK_CON_EFF_DATE).Text = Nvl(pEquipInfo.sConEffDate, gConstMskDate)
   mskDate(CONST_MSK_CON_END_DATE).Text = Nvl(pEquipInfo.sConEndDate, gConstMskDate)
   Call SetCboEquipWorkTypeCode(pEquipInfo.sWorkTypeCode)
   If pEquipInfo.sWorkTypeCode = "" Then txtEquipWorkTypeName.Text = ""
   txtEquipRentGroupCode.Text = pEquipInfo.sEqTypeCode & "-" & pEquipInfo.sRentGroupCode
   txtEquipRentGroupName.Text = pEquipInfo.sRentGroupName
   txtEquipTransport.Text = pEquipInfo.sTransport
   
   sRenterTypeCode = GetCboRenterTypeCode
'   Select Case m_EquipRent.sRenterType
   Select Case sRenterTypeCode
      Case RENTER_TYPE_CODE_A
         mskEquipWorkOrg.Text = Format_Org(pEquipInfo.sWorkOrgCode)
         txtEquipWorkOrgName.Text = pEquipInfo.sWorkOrgName
         txtEquipWorkPlace.Text = ""
         mskEquipWorkOrg.Visible = True
         cmdEquipWorkOrg.Visible = True
         txtEquipWorkOrgName.Visible = True
         txtEquipWorkPlace.Visible = False
      Case Else
         mskEquipWorkOrg.Text = gConstOrgFormat
         txtEquipWorkOrgName.Text = ""
         txtEquipWorkPlace.Text = pEquipInfo.sWorkPlace
         mskEquipWorkOrg.Visible = False
         cmdEquipWorkOrg.Visible = False
         txtEquipWorkOrgName.Visible = False
         txtEquipWorkPlace.Visible = True
   End Select
   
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
            txtEquipRentTime(0).Text = pEquipInfo.nHours
            txtEquipRentTime(1).Text = ""
      End Select
   End If
   
   txtEquipRentRate.Text = FormatMoney(pEquipInfo.sRentRate)
   txtEquipOTRate.Text = FormatMoney(pEquipInfo.sOTRate)
   'txtEquipOTRate.tag = FormatMoney(pEquipInfo.sOTRate)  'เก็บค่าใน Tag ด้วย เพื่อใช้สำหรับ แสดงหรือซ่อน ตาม DOC DATE ที่เปลี่ยนไป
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
   
   If Not bFormLoad Then GoTo BEFORE_EXIT


   'tEquipInfo_RentRate
   m_tmpEquipInfo.sDriveRate = ""
   m_tmpEquipInfo.sRateBookType = ""
   m_tmpEquipInfo.sRateBookName = ""
   m_tmpEquipInfo.sRentRate = ""
   m_tmpEquipInfo.sOTRate = ""
   m_tmpEquipInfo.sRateStepNo = ""
   m_tmpEquipInfo.sRateDocNo = ""
   m_tmpEquipInfo.bEquipOTFlag = False
   
   Call FillEquipInfo_RentRate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearEquipInfo_RentRate")
   Err.Raise gErrhandler.LastErrNo, "ClearEquipInfo_RentRate", gErrhandler.LastErrMsg
End Sub
Private Sub ChkModecboRenterType()
On Error GoTo ErrHandle

   Call EnabledControl(cboRenterType, ChkDisableCboRenter And (mMode = Add Or mMode = edit) And (mSubMode <> Add And mSubMode <> edit))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkModecboRenterType")
   Err.Raise gErrhandler.LastErrNo, "ChkModecboRenterType", gErrhandler.LastErrMsg
End Sub

Private Sub FillEquipInfo_RentRate()
Call LockFilling
On Error GoTo ErrHandle

   txtEquipRentRate.Text = FormatMoney(m_tmpEquipInfo.sRentRate)
   txtEquipOTRate.Text = FormatMoney(m_tmpEquipInfo.sOTRate)
   'txtEquipOTRate.tag = FormatMoney(m_tmpEquipInfo.sOTRate)  'เก็บค่าใน Tag ด้วย เพื่อใช้สำหรับ แสดงหรือซ่อน ตาม DOC DATE ที่เปลี่ยนไป
   txtEquipDriveRate.Text = FormatMoney(m_tmpEquipInfo.sDriveRate)
   If Len(m_tmpEquipInfo.sRentRate) > 0 Then
      cmdEquipRentDetail.Enabled = True
      cboRenterType.Enabled = False
   Else
      cmdEquipRentDetail.Enabled = False
      Call ChkModecboRenterType
   End If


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
Dim sRenterTypeCode As String
Dim sFlagRateDoh As String

   Call ClearEquipInfo_RentRate


   If Not Validate_Date(mskDate(CONST_MSK_CON_EFF_DATE).Text, bValidate, , lblDate(CONST_MSK_CON_EFF_DATE), , False) Then
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_MSK_CON_END_DATE).Text, False, , lblDate(CONST_MSK_CON_END_DATE), , False) Then
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   sConEffDate = DateDMY2YMD(mskDate(CONST_MSK_CON_EFF_DATE).Text)
   sRentTypeCode = GetCboEquipRentTypeCode
   sRenterTypeCode = GetCboRenterTypeCode
   sFlagRateDoh = GetFlagRateDoh(sRenterTypeCode)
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
   nMonths = val(txtEquipRentTime(0).Text)
   nDays = val(txtEquipRentTime(1).Text)
   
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

      m_tmpEquipInfo.sConEffDate = sConEffDate
      m_tmpEquipInfo.sConEndDate = sConEndDate
      m_tmpEquipInfo.sRentTime = sRentTime
      m_tmpEquipInfo.dRentTime = Round(dRentTime, 6)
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
   
   If Len(m_tmpEquipInfo.sRentRate) > 0 Then
      dRentRate = val(m_tmpEquipInfo.sRentRate)
      If m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_YEARLY Then dRentRate = dRentRate / 12
   End If

   If Len(m_tmpEquipInfo.sRentRate) > 0 And m_tmpEquipInfo.dRentTime > 0 Then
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
      
      txtTotalRentAmt.Text = FormatMoney(m_EquipRent.sRentAmt)
      txtTotalDriveAmt.Text = FormatMoney(m_EquipRent.sDriveAmt)
      txtTotalSumRent.Text = FormatMoney(m_EquipRent.sSumRentDriveAmt)
   Else
      m_EquipRent.sRentAmt = ""
      m_EquipRent.sDriveAmt = ""
      m_EquipRent.sSumRentDriveAmt = ""
      
      txtTotalRentAmt.Text = ""
      txtTotalDriveAmt.Text = ""
      txtTotalSumRent.Text = ""
   End If

   Call OnReCalculateNetAmt

BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnReCalculateSumAmt")
   Err.Raise gErrhandler.LastErrNo, "OnReCalculateSumAmt", gErrhandler.LastErrMsg
End Sub

Private Sub OnReCalculateNetAmt()
Call LockFilling
On Error GoTo ErrHandle
Dim dNetAmt As Double
   
   If mMode = Add Then
      m_EquipRent.sVatPercent = m_sVatRate
      txtVatPercent.Text = m_sVatRate
   End If
   If Len(m_EquipRent.sSumRentDriveAmt) > 0 Then
      dNetAmt = CDbl(UnFormat_Number(m_EquipRent.sSumRentDriveAmt))
      
      'ลบ Discount
      If chkDiscountFlag.value = vbChecked Then
         If Len(txtDiscountPercent.Text) > 0 Then
            'Recalculate Discount
            m_EquipRent.sDiscountAmt = RoundMoney(dNetAmt * CDbl(UnFormat_Number(txtDiscountPercent.Text)) / 100#)
            txtDiscountAmt.Text = RoundMoney(Round(CDbl(UnFormat_Number(m_EquipRent.sDiscountAmt))))
         End If
         dNetAmt = dNetAmt - CDbl(UnFormat_Number(txtDiscountAmt.Text))
      End If
      txtAmtAfterDiscount.Text = FormatMoney(RoundMoney(dNetAmt))
      
      'ลบ Vat
      If Len(m_EquipRent.sVatPercent) > 0 Then
         'Recalculate VAT
         m_EquipRent.sVatAmt = RoundMoney(dNetAmt * CDbl(UnFormat_Number(m_EquipRent.sVatPercent)) / 100#)
         dNetAmt = dNetAmt + val(m_EquipRent.sVatAmt)
      End If
      txtNetRentAmt.Text = FormatMoney(RoundMoney(dNetAmt))
      
      If chkBailFlag.value = vbChecked Then
         If Len(txtBailPercent.Text) > 0 Then
            'Recalcuate Bail
            m_EquipRent.sBailAmt = RoundMoney(CDbl(UnFormat_Number(m_EquipRent.sSumRentDriveAmt)) * CDbl(UnFormat_Number(txtBailPercent.Text)) / 100#)
            txtBailAmt.Text = FormatInputMoney(m_EquipRent.sBailAmt)
         End If
      End If
   Else
      m_EquipRent.sDiscountAmt = ""
      m_EquipRent.sVatAmt = ""
      m_EquipRent.sBailAmt = ""
      txtDiscountAmt.Text = ""
      txtAmtAfterDiscount.Text = ""
      txtNetRentAmt.Text = ""
      txtBailAmt.Text = ""
   End If
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnReCalculateNetAmt")
   Err.Raise gErrhandler.LastErrNo, "OnReCalculateNetAmt", gErrhandler.LastErrMsg
End Sub

Private Function E2_GetEquipRent(ByVal sDocNo As String, ByVal sRentType As String, ByRef pEquipRentInfo As tEquipRentInfo, Optional bFillDate As Boolean = True) As Boolean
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
   If Not bFillDate Then
      If Not SASDAddVar(gSASc, pSASD_In, "COPY_FLAG", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD_In, "COPY_FLAG", "N") Then GoTo BEFORE_EXIT
   End If
   
   
   If Not CallService(gSASc, "E2_GetEquipRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   pEquipRentInfo.sVatPercent = m_sVatRate
   If Not bFillDate Then GoTo ON_COPY
   pEquipRentInfo.sRentId = SASDGetValue(gSASc, pSASD_Out, "RENT_ID")
   pEquipRentInfo.sDocNo = sDocNo
   pEquipRentInfo.sDocDate = SASDGetValue(gSASc, pSASD_Out, "DOC_DATE")
   pEquipRentInfo.sFlagAppr = SASDGetValue(gSASc, pSASD_Out, "FLAG_APPR")
   pEquipRentInfo.sNewFlag = SASDGetValue(gSASc, pSASD_Out, "NEW_FLAG")
   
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
   pEquipRentInfo.sRentKeepDay = SASDGetValue(gSASc, pSASD_Out, "RENT_KEEP_DAY")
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
   
   pEquipRentInfo.sGatherFlag = SASDGetValue(gSASc, pSASD_Out, "GATHER_FLAG")
   pEquipRentInfo.sBudgetYear = SASDGetValue(gSASc, pSASD_Out, "BUDGET_YEAR")
   pEquipRentInfo.sSetQuanity = SASDGetValue(gSASc, pSASD_Out, "SET_QUANTITY")
   
   pEquipRentInfo.sOTFlag = SASDGetValue(gSASc, pSASD_Out, "OT_FLAG")
   
   pEquipRentInfo.sCanCelFlag = SASDGetValue(gSASc, pSASD_Out, "CANCEL_FLAG")
   
   m_allCancelBeforeFlag = SASDGetValue(gSASc, pSASD_Out, "ALL_CANCEL_BEFORE_FLAG")
   
   If m_allCancelBeforeFlag = CANCEL_FLAG_Y Then
         Dim pMsgDetail As String
         pMsgDetail = SASDGetValue(gSASc, pSASD_Out, "RET_MSG_TH")
         Call MsgBox(pMsgDetail, vbExclamation, MSG_TITLE_INFORMATION, , , True)
   End If
   
   If Len(pEquipRentInfo.sRentAmt) > 0 Or Len(pEquipRentInfo.sDriveAmt) > 0 Then
      pEquipRentInfo.sSumRentDriveAmt = RoundMoney(CDbl(UnFormat_Number(pEquipRentInfo.sRentAmt)) + val(pEquipRentInfo.sDriveAmt))
   End If
   If CDbl(UnFormat_Number(pEquipRentInfo.sDiscountAmt)) > 0 Then
      pEquipRentInfo.bDiscountFlag = True
      If CDbl(UnFormat_Number(pEquipRentInfo.sDiscountPercent)) = 0 Then pEquipRentInfo.sDiscountPercent = ""
   End If
   If CDbl(UnFormat_Number(pEquipRentInfo.sBailAmt)) > 0 Then
      pEquipRentInfo.bBailFlag = True
      If CDbl(UnFormat_Number(pEquipRentInfo.sBailPercent)) = 0 Then pEquipRentInfo.sBailPercent = ""
   End If
ON_COPY:
Dim sWorkTypeName As String
Dim sRentTypeName As String
Dim tmp As String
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
            
            If bFillDate Then
               sInternalEffDate = pPipeData.GetValue(i)
               .sConEffDate = ThaiDate(sInternalEffDate)
               sInternalEndDate = pPipeData.GetValue(i)
               .sConEndDate = ThaiDate(sInternalEndDate)
               .sRentTime = pPipeData.GetValue(i)
               .sRentRate = pPipeData.GetValue(i)
               .sSumRent = pPipeData.GetValue(i)
            Else
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
            End If
            .sWorkTypeCode = pPipeData.GetValue(i)
            sWorkTypeName = pPipeData.GetValue(i)
            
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
            
            If bFillDate Then
               .sRentAmt = pPipeData.GetValue(i)
               .bDriveFlag = (pPipeData.GetValue(i) = "Y")
               .sDriveRate = pPipeData.GetValue(i)
               .sDriveAmt = pPipeData.GetValue(i)
            Else
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
            End If
            .sWorkPlace = pPipeData.GetValue(i)
            
            If bFillDate Then
               .sRateBookType = pPipeData.GetValue(i)
               .sRateBookName = pPipeData.GetValue(i)
               .sRateDocNo = pPipeData.GetValue(i)
               .sMonthRateStep = pPipeData.GetValue(i)
               .sRateStepNo = pPipeData.GetValue(i)
               .sOTRate = pPipeData.GetValue(i)
            Else
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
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

   If pEquipRentInfo.sRenterType = RENTER_TYPE_CODE_A Then
      Call InitCboEquipWorkType
      EnabledControl cboRentMoneyType
      If cboRentMoneyType.ListCount > 0 Then cboRentMoneyType.Text = "คลังจังหวัด"
   Else
      Call InitCboEquipWorkType
      Call SetCboRentMoneyType("")
      Call SetCboEquipWorkTypeCode("O")
      DisabledControl cboRentMoneyType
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

Private Function E2_GetEquipRentOld(ByVal sDocNo As String, ByVal sRentType As String, ByRef pEquipRentInfo As tEquipRentInfo, Optional bFillDate As Boolean = True) As Boolean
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

   E2_GetEquipRentOld = False

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TYPE", sRentType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetEquipRentOld", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   pEquipRentInfo.sVatPercent = m_sVatRate
   If Not bFillDate Then GoTo ON_COPY
   pEquipRentInfo.sRentId = SASDGetValue(gSASc, pSASD_Out, "RENT_ID")
   pEquipRentInfo.sDocNo = sDocNo
   pEquipRentInfo.sDocDate = SASDGetValue(gSASc, pSASD_Out, "DOC_DATE")
   pEquipRentInfo.sFlagAppr = SASDGetValue(gSASc, pSASD_Out, "FLAG_APPR")
   pEquipRentInfo.sNewFlag = SASDGetValue(gSASc, pSASD_Out, "NEW_FLAG")
   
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
   pEquipRentInfo.sRentKeepDay = SASDGetValue(gSASc, pSASD_Out, "RENT_KEEP_DAY")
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
   
   pEquipRentInfo.sGatherFlag = SASDGetValue(gSASc, pSASD_Out, "GATHER_FLAG")
   pEquipRentInfo.sBudgetYear = SASDGetValue(gSASc, pSASD_Out, "BUDGET_YEAR")
   pEquipRentInfo.sSetQuanity = SASDGetValue(gSASc, pSASD_Out, "SET_QUANTITY")
   pEquipRentInfo.sOTFlag = SASDGetValue(gSASc, pSASD_Out, "OT_FLAG")
   
   If Len(pEquipRentInfo.sRentAmt) > 0 Or Len(pEquipRentInfo.sDriveAmt) > 0 Then
      pEquipRentInfo.sSumRentDriveAmt = RoundMoney(CDbl(UnFormat_Number(pEquipRentInfo.sRentAmt)) + val(pEquipRentInfo.sDriveAmt))
   End If
   If CDbl(UnFormat_Number(pEquipRentInfo.sDiscountAmt)) > 0 Then
      pEquipRentInfo.bDiscountFlag = True
      If CDbl(UnFormat_Number(pEquipRentInfo.sDiscountPercent)) = 0 Then pEquipRentInfo.sDiscountPercent = ""
   End If
   If CDbl(UnFormat_Number(pEquipRentInfo.sBailAmt)) > 0 Then
      pEquipRentInfo.bBailFlag = True
      If CDbl(UnFormat_Number(pEquipRentInfo.sBailPercent)) = 0 Then pEquipRentInfo.sBailPercent = ""
   End If
ON_COPY:
Dim sWorkTypeName As String
Dim sRentTypeName As String
Dim tmp As String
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
            
            If bFillDate Then
               sInternalEffDate = pPipeData.GetValue(i)
               .sConEffDate = ThaiDate(sInternalEffDate)
               sInternalEndDate = pPipeData.GetValue(i)
               .sConEndDate = ThaiDate(sInternalEndDate)
               .sRentTime = pPipeData.GetValue(i)
               .sRentRate = pPipeData.GetValue(i)
               .sSumRent = pPipeData.GetValue(i)
            Else
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
            End If
            .sWorkTypeCode = pPipeData.GetValue(i)
            sWorkTypeName = pPipeData.GetValue(i)
            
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
            
            If bFillDate Then
               .sRentAmt = pPipeData.GetValue(i)
               .bDriveFlag = (pPipeData.GetValue(i) = "Y")
               .sDriveRate = pPipeData.GetValue(i)
               .sDriveAmt = pPipeData.GetValue(i)
            Else
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
            End If
            .sWorkPlace = pPipeData.GetValue(i)
            
            If bFillDate Then
               .sRateBookType = pPipeData.GetValue(i)
               .sRateBookName = pPipeData.GetValue(i)
               .sRateDocNo = pPipeData.GetValue(i)
               .sMonthRateStep = pPipeData.GetValue(i)
               .sRateStepNo = pPipeData.GetValue(i)
               .sOTRate = pPipeData.GetValue(i)
            Else
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
               tmp = pPipeData.GetValue(i)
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

   If pEquipRentInfo.sRenterType = RENTER_TYPE_CODE_A Then
      Call InitCboEquipWorkType
      EnabledControl cboRentMoneyType
      If cboRentMoneyType.ListCount > 0 Then cboRentMoneyType.Text = "คลังจังหวัด"
   Else
      Call InitCboEquipWorkType
      Call SetCboRentMoneyType("")
      Call SetCboEquipWorkTypeCode("O")
      DisabledControl cboRentMoneyType
   End If
   
   
   E2_GetEquipRentOld = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetEquipRentOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_GetEquipInstalRent(ByVal sRentId As String, ByRef pEquipRent As tEquipRentInfo) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pPipeData As clsPipeData
Dim nRowCount As Long
Dim nColCount As Long
Dim i As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_ID", sRentId) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetEquipInstalRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT

Dim sNInstalId As String
Dim sNRentID As String
Dim sNInstalNo As String
Dim sNBudgetEquipType As String
Dim sNCurrentFlag As String
Dim sNInstalRentDays As String
Dim sNInstalFromDate As String
Dim sNInstalToDate As String
Dim sNInstalRentAmt As String
Dim sNInstalDriveAmt As String
Dim sNInstalDiscountPercent As String
Dim sNInstalDiscountAmt As String
Dim sNInstalVatPercent As String
Dim sNInstalVatAmt As String
Dim sNNetInstalRentAmt As String
Dim sNCalInstalRentId As String
Dim sNCreateUser As String
Dim sNCreateDtm As String
Dim sNUpdateUser As String
Dim sNUpdateDtm As String

   'Instalment
   nRowCount = val(SASDGetValue(gSASc, pSASD_Out, "ROW_COUNT_N"))
   nColCount = val(SASDGetValue(gSASc, pSASD_Out, "COL_COUNT_N"))
   If nRowCount > 0 Then
      pEquipRent.nInstal = nRowCount
      ReDim pEquipRent.aInstal(0 To nRowCount - 1)
   
      Set pPipeData = New clsPipeData
      If Not pPipeData.init(gSASc, RowPipe, nRowCount, nColCount, pSASD_Out) Then GoTo BEFORE_EXIT
      For i = 0 To nRowCount - 1
         Call pPipeData.SetValue(i, "N")

         pEquipRent.aInstal(i).sNInstalId = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNRentID = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalNo = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNBudgetEquipType = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNCurrentFlag = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalRentDays = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalFromDate = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalToDate = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalInvDate = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalRentAmt = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalDriveAmt = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalDiscountPercent = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalDiscountAmt = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalVatPercent = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNInstalVatAmt = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNNetInstalRentAmt = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNCalInstalRentId = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNCalOTAmt = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNCalInstalRentAmt = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNFineAmt = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNCreateUser = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNCreateDtm = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNUpdateUser = pPipeData.GetValue(i)
         pEquipRent.aInstal(i).sNUpdateDtm = pPipeData.GetValue(i)
      Next
   Else
      Erase pEquipRent.aInstal
      pEquipRent.nInstal = 0
   End If
   
   'Instalment Detail
   nRowCount = val(SASDGetValue(gSASc, pSASD_Out, "ROW_COUNT_D"))
   nColCount = val(SASDGetValue(gSASc, pSASD_Out, "COL_COUNT_D"))
   If nRowCount > 0 Then
      pEquipRent.nInstalD = nRowCount
      ReDim pEquipRent.aInstalD(0 To nRowCount - 1)
   
      Set pPipeData = New clsPipeData
      If Not pPipeData.init(gSASc, RowPipe, nRowCount, nColCount, pSASD_Out) Then GoTo BEFORE_EXIT
      For i = 0 To nRowCount - 1
         Call pPipeData.SetValue(i, "D")

         pEquipRent.aInstalD(i).sDInstalDId = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDInstalId = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDDohId = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDRentTypeCode = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDRentMonths = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDRentWeeks = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDRentDays = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDRentTimes = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDRentFromDate = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDRentToDate = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDCalInstalRentDId = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDDohNo = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDInstalNo = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDCalOTAmt = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDRentAmt = pPipeData.GetValue(i)
         pEquipRent.aInstalD(i).sDFineAmt = pPipeData.GetValue(i)
      Next
   Else
      Erase pEquipRent.aInstalD
      pEquipRent.nInstalD = 0
   End If

   E2_GetEquipInstalRent = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetEquipInstalRent")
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
Dim sRenterType As String
Dim serviceName As String

   
   sRenterType = GetCboRenterTypeCode
   pSASD_In = gSASc.SASDAlloc
   
   
   If val(chkGather.value) <> 0 Then
      serviceName = "E2_InsEquipRentGather"
   Else
      serviceName = "E2_InsEquipRent"
   End If
   
   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
   If Len(pEquipRentInfo.sRentId) = 0 Then
      sServiceOption = SERVICE_OPTION_INSERT
   Else
      sServiceOption = SERVICE_OPTION_UPDATE
   End If
   If Not SASDAddVar(gSASc, pSASD_In, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_ID", pEquipRentInfo.sRentId) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "REMARK", m_EquipRent.sREMARK) Then GoTo BEFORE_EXIT
   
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
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_KEEP_DAY", pEquipRentInfo.sRentKeepDay) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "DISCOUNT_FLAG", IIf(UnFormat_Number(pEquipRentInfo.sDiscountAmt) > 0, "Y", "N")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "DISCOUNT_PERCENT", pEquipRentInfo.sDiscountPercent) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "DISCOUNT_AMT", pEquipRentInfo.sDiscountAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BAIL_FLAG", IIf(pEquipRentInfo.bBailFlag, "Y", "N")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BAIL_PERCENT", pEquipRentInfo.sBailPercent) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BAIL_AMT", pEquipRentInfo.sBailAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_RENTER_NAME", pEquipRentInfo.sSignRenterName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_RENTER_POS", pEquipRentInfo.sSignRenterPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_RENTER_DATE", pEquipRentInfo.sSignRenterDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_LESSOR_NAME", pEquipRentInfo.sSignLessorName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_LESSOR_POS", pEquipRentInfo.sSignLessorPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SIGN_LESSOR_DATE", pEquipRentInfo.sSignLessorDate) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD_In, "GATHER_FLAG", pEquipRentInfo.sGatherFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_YEAR", pEquipRentInfo.sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SET_QUANTITY", pEquipRentInfo.sSetQuanity) Then GoTo BEFORE_EXIT
   
   For i = 0 To pEquipRentInfo.nEquip - 1
      If Not SASDAddVar_Array(gSASc, pSASD_In, "SEQ_NUM", CStr(i + 1), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DOH_ID", pEquipRentInfo.aEquip(i).sDohId, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DOH_NO", pEquipRentInfo.aEquip(i).sDohNo, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "CON_EFF_DATE", DateDMY2YMD(pEquipRentInfo.aEquip(i).sConEffDate), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "CON_END_DATE", DateDMY2YMD(pEquipRentInfo.aEquip(i).sConEndDate), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "SUM_RENT", pEquipRentInfo.aEquip(i).sSumRent, i) Then GoTo BEFORE_EXIT
      If pEquipRentInfo.sRenterType = RENTER_TYPE_CODE_A Then
         If Not SASDAddVar_Array(gSASc, pSASD_In, "WORK_ORG_ID", pEquipRentInfo.aEquip(i).sWorkOrgId, i) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar_Array(gSASc, pSASD_In, "WORK_PLACE", pEquipRentInfo.aEquip(i).sWorkPlace, i) Then GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSASc, pSASD_In, "TRANSPORT", pEquipRentInfo.aEquip(i).sTransport, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "WORK_TYPE_CODE", pEquipRentInfo.aEquip(i).sWorkTypeCode, i) Then GoTo BEFORE_EXIT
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
            If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_TIME", pEquipRentInfo.aEquip(i).nHours, i) Then GoTo BEFORE_EXIT
      End Select
      'RENT_RATE, RENT_AMT ... ส่งไป Service ก็ไปหาใหม่
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_RATE", pEquipRentInfo.aEquip(i).sRentRate, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_AMT", pEquipRentInfo.aEquip(i).sRentAmt, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DRIVE_FLAG", IIf(pEquipRentInfo.aEquip(i).bDriveFlag, "Y", "N"), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DRIVE_RATE", IIf(pEquipRentInfo.aEquip(i).bDriveFlag, pEquipRentInfo.aEquip(i).sDriveRate, "0.00"), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "DRIVE_AMT", pEquipRentInfo.aEquip(i).sDriveAmt, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RATE_BOOK_TYPE", pEquipRentInfo.aEquip(i).sRateBookType, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RATE_AGE", "", i) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSASc, pSASD_In, "EQ_TYPE_CODE", pEquipRentInfo.aEquip(i).sEqTypeCode, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD_In, "RENT_GROUP_CODE", pEquipRentInfo.aEquip(i).sRentGroupCode, i) Then GoTo BEFORE_EXIT
   Next
   If Not SASDAddVar(gSASc, pSASD_In, "ROWS", CStr(pEquipRentInfo.nEquip)) Then GoTo BEFORE_EXIT
   
   If sServiceOption = SERVICE_OPTION_INSERT Then
   
      If Not CallService(gSASc, serviceName, pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
      Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
      pEquipRentInfo.sRentId = SASDGetValue(gSASc, pSASD_Out, "RENT_ID")
   Else
      If Not CallService(gSASc, serviceName, pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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
         pMsg = "ไม่สามารถยืนยันสัญญาเช่าได้ เนื่องจาก พบ EC1 ที่บันทึกไม่ตรงกับช่วงวันที่เช่า ต้องทำการลบ EC1 ออกก่อน ดังนี้ " & vbCrLf & pMsg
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
   
   If Not SASDAddVar(gSASc, pSASD_In, "SERVICE_OPTION", "3") Then GoTo BEFORE_EXIT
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
   
   If SASDGetValue(gSASc, pSASD_Out, "RENT_FLAG") = "N" Then
      Call MsgBox("ข้อมูลรหัสเครื่องจักรกล " & pEquipInfo.sEqTypeCode & " ไม่อนุญาติให้เช่า", vbExclamation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   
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
'Dim docDate As String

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
      pEquipInfo.bEquipOTFlag = IIf(SASDGetValue(gSASc, pSASD_Out, "EQUIP_OT_FLAG") = "Y", True, False)
      
      pEquipInfo.sOTRate = "0"
'      docDate = DateDMY2YMD(mskDate(CONST_MSK_DOC_DATE).Text)
'      If StrComp(gRentOTImplementDate, docDate) <= 0 Then
'         If m_EquipRent.sOTFlag = "Y" Or m_EquipRent.sOTFlag = "" Then
'            pEquipInfo.sOTRate = SASDGetValue(gSASc, pSASD_Out, "OT_RENT_RATE")
'         End If
'      End If
      pEquipInfo.sOTRate = SASDGetValue(gSASc, pSASD_Out, "OT_RENT_RATE")

'      If m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_YEARLY Then
'         pEquipInfo.sDriveRate = pEquipInfo.sDriveRate / 12
'         pEquipInfo.sDriveRate = Round(pEquipInfo.sDriveRate, 2)
'      End If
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

Private Function E2_GetVat(ByRef sVatRate As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim pCode As Long
   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_GetVat", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = val(gSASc.SASDGetValue(pSASD_Out, "RET_CODE"))
   If pCode = RET_DATA_NOT_FOUND Then
      sVatRate = ""
      E2_GetVat = True
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, pSASD_Out, pCode, , False) Then GoTo BEFORE_EXIT
   
   sVatRate = SASDGetValue(gSASc, pSASD_Out, "VAT_RATE")
   E2_GetVat = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetVat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function E2_GetRenter(ByVal sRenterType As String, ByVal sRenterCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENTER_TYPE", sRenterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENTER_CODE", sRenterCode) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_GetRenter", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   m_EquipRent.sRenterID = SASDGetValue(gSASc, pSASD_Out, "RENTER_ID")
   m_EquipRent.sRenterType = SASDGetValue(gSASc, pSASD_Out, "RENTER_TYPE")
   m_EquipRent.sRenterCode = SASDGetValue(gSASc, pSASD_Out, "RENTER_CODE")
   m_EquipRent.sRenterTitleName = SASDGetValue(gSASc, pSASD_Out, "RENTER_TITLE_NAME")
   m_EquipRent.sRenterFirstName = SASDGetValue(gSASc, pSASD_Out, "RENTER_FIRST_NAME")
   m_EquipRent.sRenterLastName = SASDGetValue(gSASc, pSASD_Out, "RENTER_LAST_NAME")
   
   E2_GetRenter = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetRenter")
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


Private Function E2_GetRenterDesc(ByVal sRentType As String, ByRef sSignRenterName As String, ByRef sSignRenterPos As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
   

   pSASD_In = gSASc.SASDAlloc

   If mMode <> Add Then GoTo BEFORE_EXIT
   
   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_TYPE", sRentType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENTER_CODE", txtRenterCode.Text) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_GetRenterDesc", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   sSignRenterName = SASDGetValue(gSASc, pSASD_Out, "SIGN_RENTER_NAME")
   sSignRenterPos = SASDGetValue(gSASc, pSASD_Out, "SIGN_RENTER_POS")
   txtSignRenterName.Text = sSignRenterName
   txtSignRenterPos.Text = sSignRenterPos
   E2_GetRenterDesc = True
   
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetRenterDesc")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Sub grdInstal_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If RowBuffer.value(CONST_INSTAL_NO + 1) = "รวม" Then
      RowBuffer.CellStyle(CONST_INSTAL_NO + 1) = grdInstal.FormatStyles(8).Name
   End If
    
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdInstal_RowFormat")
   Err.Raise gErrhandler.LastErrNo, "grdInstal_RowFormat", gErrhandler.LastErrMsg
End Sub

Private Sub mFrmEMSS201_3_Refresh()
On Error GoTo ErrHandle
Call LockFilling
   Dim i As Long
   Dim effDate As String
   Dim eqInfo As tEquipInfo
            
   Set m_arrGather = New CgrdArray
   
   
   With mFrmEMSS201_3
            
      m_arrEquip.Clear
      Erase m_EquipRent.aEquip
      m_EquipRent.nEquip = 0
      
      Call CloneCGridArray(.pArrayEquip, m_arrGather)
      txtBudgetYear.Text = .txtBudgetYear.Text
      txtSetQuantity.Text = .txtSetQuantity.Text
      m_tmpEquipInfo.sRateDocNo = .pRateDocNO
      m_tmpEquipInfo.sWorkOrgCode = Format_Org(.mskEquipWorkOrg.Text, False)
      m_tmpEquipInfo.sWorkOrgId = .mskEquipWorkOrg.tag
      m_tmpEquipInfo.sWorkOrgName = .txtEquipWorkOrgName.Text
      m_tmpEquipInfo.sWorkTypeCode = .cboEquipWorkType.Text
      m_tmpEquipInfo.sTransport = .txtEquipTransport.Text
      m_tmpEquipInfo.sConEffDate = .txtEffDate.Text
      m_tmpEquipInfo.sConEndDate = .txtExpDate.Text
      With m_tmpEquipInfo
         .bDriveFlag = False
         .dRentTime = 12
         .nDays = 0
         .nHours = 0
         .nMonths = 12
         .nWeeks = 0
         .sDriveAmt = "0"
         .sDriveRate = ""
         .sMonthRateStep = "12"
         .sOwnOrgCode = gUser.ORG_FULLCODE
         .sOwnOrgId = gUser.ORG_ID
         .sOwnOrgName = gUser.ORG_NAME
         .sRateBookName = "บัญชีอัตราค่าเช่าสำหรับชุดเครื่องจักรประจำหมวดการทางแบบเหมาจ่ายรายปี"
         .sRateBookType = "5"
         .sRateStepNo = "1"
         .sRentTime = "12"
         .sRentTypeCode = EQUIP_RENT_TYPE_YEARLY 'GetEquipRentTypeName (EQUIP_RENT_TYPE_YEARLY)
         .sUseTypeCode = ""
         .sUseTypeName = ""
         .sWorkPlace = ""
         For i = 1 To m_arrGather.ItemCount
            
            .sDohId = m_arrGather(i, COL_EQUIP_RENT.DOH_ID)
            .sDohNo = Format_Machine(m_arrGather(i, COL_EQUIP_RENT.DOH_NO), False)
            If m_arrEquip.FindPattern(CONST_EQUIP_DOH_NO, m_arrGather(i, COL_EQUIP_RENT.DOH_NO)) <> 0 Then GoTo NEXT_LOOP
            .sEqDohNo = Format_DohId(m_arrGather(i, COL_EQUIP_RENT.EQ_DOH_NO), False)
            .sEqTypeCode = m_arrGather(i, COL_EQUIP_RENT.EQ_TYPE_CODE)
            .sRentAmt = UnFormat_Number(m_arrGather(i, COL_EQUIP_RENT.RENT_RATE))
            .sRentGroupCode = m_arrGather(i, COL_EQUIP_RENT.RENT_GROUP_CODE)
            .sRentGroupName = m_arrGather(i, COL_EQUIP_RENT.RENT_GROUP_NAME)
            .sRentRate = UnFormat_Number(m_arrGather(i, COL_EQUIP_RENT.RENT_RATE))
            .sSumRent = UnFormat_Number(m_arrGather(i, COL_EQUIP_RENT.RENT_RATE))
            .bEquipOTFlag = False
            .sOTRate = "0"
            
            eqInfo.sDohId = .sDohId
            eqInfo.bEquipOTFlag = False
            eqInfo.sOTRate = "0"
            
            effDate = modDate.DateDMY2YMD(.sConEffDate)

            If Len(.sDohId) > 0 And Len(effDate) > 0 Then
               If Not E2_GetCurrRentRate(eqInfo, effDate, "H", "I") Then
                  GoTo ErrHandle
               Else
                  .bEquipOTFlag = eqInfo.bEquipOTFlag
                  .sOTRate = eqInfo.sOTRate
               End If
            End If
            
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
NEXT_LOOP:
         Next i
         Call OnReCalculateSumAmt
      End With
   
   End With
   
   
   
BEFORE_EXIT:
   Call UnLockFilling
   Unload frmEMSS201_3
   Set frmEMSS201_3 = Nothing
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Unload frmEMSS201_3
   Set frmEMSS201_3 = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "mFrmEMSS201_3_Refresh")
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

Private Sub mskEquipDohNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskEquipDohNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEquipDohNo_GotFocus")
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

Private Sub txtBailAmt_Change()
If IsFilling Then Exit Sub
On Error GoTo ErrHandle

   If (mMode = Add Or mMode = edit) Then
      txtBailPercent.Text = ""
   End If
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBailAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDisCountAmt_Change()
If IsFilling Then Exit Sub
On Error GoTo ErrHandle

   If (mMode = Add Or mMode = edit) Then
      txtDiscountPercent.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDiscountAmt_Change")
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
   If Not E2_GetEquipRent(sDocNo, RENT_TYPE_R, pEquipRent) Then
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not E2_GetEquipInstalRent(pEquipRent.sRentId, pEquipRent) Then
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call OnCboRenterTypeChanged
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
Private Sub OnCmdPrint()
On Error GoTo ErrHandle

   Dim errcode As Long
   Dim cls As clsReport

   Set cls = New clsRptEMSF201
  

   Load frmPreview
   Set cls.VSPrinter = frmPreview.mSVSP

   Call cls.AddParam(Trim(txtDocNo.Text), "DOC_NO")
   Call cls.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call cls.AddParam(gUser.ORG_ID, "ORG_ID")
   Call cls.AddParam(gUser.Org_Center, "ORG_CENTER")
   Call cls.AddParam(RENT_TYPE_R, "RENT_TYPE")
   Call cls.AddParam(m_EquipRent.sOTFlag, "OT_FLAG")
   
   If Not cls.Prints(errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdPrint")
   Err.Raise gErrhandler.LastErrNo, "OnCmdPrint", gErrhandler.LastErrMsg
End Sub

Private Function ChkDisableCboRenter() As Boolean
On Error GoTo ErrHandle
Dim i As Long

   ChkDisableCboRenter = False
   
   If val(chkGather.value) <> 0 Then GoTo BEFORE_EXIT
   
   For i = 0 To m_EquipRent.nEquip - 1
      If m_EquipRent.aEquip(i).sRentRate <> "" Then GoTo BEFORE_EXIT
   Next i
   
   
   
   ChkDisableCboRenter = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkDisableCboRenter")
   Err.Raise gErrhandler.LastErrNo, "ChkDisableCboRenter", gErrhandler.LastErrMsg
End Function
Private Sub OnCmdDocNoClick(Optional onCopy As Boolean = False)
On Error GoTo ErrHandle
Dim frm As frmEMSS234
Dim sDocNo As String

   Set frm = New frmEMSS234
   frm.RENT_TYPE = RENT_TYPE_R
   frm.gRENT_ID = m_EquipRent.sRentId
   frm.IS_COPY = onCopy
   frm.FlagFixUserOrg = False
   frm.show vbModal
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   sDocNo = frm.gDOC_NO
      
Dim pEquipRent As tEquipRentInfo
   If Not E2_GetEquipRent(sDocNo, RENT_TYPE_R, pEquipRent, Not onCopy) Then
      GoTo BEFORE_EXIT
   End If

   If onCopy Then
      Call InitEquipRentOrg(pEquipRent)
      Call Cpy_EquipRent(pEquipRent)
      Call FillEquipRent(pEquipRent, bFillDocNo:=False, bFillGridOnly:=True)
      Call OnCboRenterTypeChanged
   
   Else
      If Not E2_GetEquipInstalRent(pEquipRent.sRentId, pEquipRent) Then
         GoTo BEFORE_EXIT
      End If
      Call FillEquipRent(pEquipRent, bFillDocNo:=True)
      Call SetMode(Initial)
      mLock.UnlockUI
      txtDocNo.SetFocus
   End If
   
   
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
   If dataOld Then
      cmdEquipSave.Visible = False
      cmdEquipCancel.Visible = False
      cmdEquipAct(0).Visible = False
      cmdEquipAct(1).Visible = False
      cmdEquipAct(2).Visible = False
      cmdEquipAct(3).Visible = False
   End If
   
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
   For i = 0 To 2
      If Index <> i Then
         fraTab(i).Visible = False
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDetailOld_Click(Index As Integer)
On Error GoTo ErrHandle
Dim i As Long

   fraTab(Index).Visible = True
   For i = 0 To 2
      If Index <> i Then
         fraTab(i).Visible = False
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbDetailOld_Click")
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
   If Not mLock Is Nothing Then mLock.UnlockUI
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

Private Sub txtRenterCode_Change()
If IsFilling Then Exit Sub
Call LockFilling
On Error GoTo ErrHandle
   m_EquipRent.sRenterCode = ""
   m_EquipRent.sRenterTitleName = ""
   m_EquipRent.sRenterFirstName = ""
   m_EquipRent.sRenterLastName = ""
   m_EquipRent.sRenterID = ""
   txtRenterName.Text = ""
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Function GetRenterCode()
On Error GoTo ErrHandle
Dim sRenterType As String
Dim sRenterCode As String

   sRenterCode = Trim$(txtRenterCode.Text)
   If Len(sRenterCode) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRenterType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   sRenterType = GetCboRenterTypeCode
   If Not E2_GetRenter(sRenterType, sRenterCode) Then
      mLock.UnlockUI
      txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtRenterName.Text = m_EquipRent.sRenterTitleName & " " & m_EquipRent.sRenterFirstName & " " & m_EquipRent.sRenterLastName

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRenterCode")
   Err.Raise gErrhandler.LastErrNo, "GetRenterCode", gErrhandler.LastErrMsg
End Function
Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub
Call LockFilling
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call GetRenterCode
   Call E2_GetRenterDesc(RENT_TYPE_R, m_sSignLessorName, m_sSignLessorPos)
   
BEFORE_EXIT:
   Call UnLockFilling
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdRenterCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim frm As frmEMSS275

   Set frm = New frmEMSS275
   frm.LOCK_CBO = ChkDisableCboRenter
   frm.RENTER_TYPE = GetRenterTypeCode(cboRenterType.Text)
   Load frm
   frm.show vbModal
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   m_EquipRent.sRenterType = frm.RENTER_TYPE
   m_EquipRent.sRenterID = frm.RENTER_ID
   m_EquipRent.sRenterCode = frm.RENTER_CODE
   m_EquipRent.sRenterTitleName = frm.RENTER_TITLE_NAME
   m_EquipRent.sRenterFirstName = frm.RENTER_FIRST_NAME
   m_EquipRent.sRenterLastName = frm.RENTER_LAST_NAME
   
   On Error Resume Next
   Call LockFilling
   Call SetCboRenterType(m_EquipRent.sRenterType)
   Call OnCboRenterTypeChanged
   txtRenterCode.Text = m_EquipRent.sRenterCode
   txtRenterName.Text = m_EquipRent.sRenterTitleName & " " & m_EquipRent.sRenterFirstName & " " & m_EquipRent.sRenterLastName
   Call UnLockFilling
   On Error GoTo ErrHandle
   
   Call E2_GetRenterDesc(RENT_TYPE_R, m_sSignLessorName, m_sSignLessorPos)
   Call SetSubMode(mSubMode)
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frm Is Nothing Then
      Unload frm
      Set frm = Nothing
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenterCode_Click")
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
      Call GetResMsg(0, "เครื่องจักรกลหมายเลข " & mskEquipDohNo.Text & " มีการบันทึกประกาศขายทอดตลาดแล้ว ไม่สามารถเช่าได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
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
   If sRentTypeCode = EQUIP_RENT_TYPE_YEARLY Then
      DisabledControl cboInstalType
      cboInstalType.Text = "เก็บรายเดือน"
'   Else
'      EnabledControl cboInstalType
'      cboInstalType.listindex = 0
   End If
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

Private Sub cboEquipWorkType_Click()
On Error GoTo ErrHandle
Dim s As String
   Dim i As Long
   
   If cboEquipWorkType.listIndex < 0 Then GoTo BEFORE_EXIT
   If UBound(m_aWorkType) < 0 Then GoTo BEFORE_EXIT
   
   For i = 0 To UBound(m_aWorkType)
      If cboEquipWorkType.Text = m_aWorkType(i).sWorkTypeCode Then
         s = m_aWorkType(i).sWorkTypeName
      End If
   Next i
   
   txtEquipWorkTypeName.Text = s
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipWorkType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipWorkType_Click")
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

Private Sub OnChkDiscountFlagChanged()
   If chkDiscountFlag.value = vbChecked Then
      EnabledControl txtDiscountPercent
      EnabledControl txtDiscountAmt
      m_EquipRent.bDiscountFlag = True
   Else
      txtDiscountPercent.Text = ""
      txtDiscountAmt.Text = ""
      DisabledControl txtDiscountPercent
      DisabledControl txtDiscountAmt
      
      m_EquipRent.sDiscountPercent = ""
      m_EquipRent.sDiscountAmt = ""
      OnReCalculateNetAmt
      m_EquipRent.bDiscountFlag = False
   End If
End Sub
Private Function OnTxtDiscountPercentChanged(Optional ByVal bValidate As Boolean = True) As Boolean
Call LockFilling
On Error GoTo ErrHandle
Dim dPercent As Double
Dim bValid As Boolean

   bValid = True
   If Len(txtDiscountPercent.Text) > 0 Then
      m_EquipRent.sDiscountPercent = ""
      m_EquipRent.sDiscountAmt = ""
      bValid = ValidateFloating(txtDiscountPercent.Text, dPercent, True, chkDiscountFlag.Caption, bValidate, 1, 100, bAllowZero:=False)
      If bValid And Len(m_EquipRent.sSumRentDriveAmt) > 0 Then
         m_EquipRent.sDiscountPercent = RoundPercent(dPercent)
         m_EquipRent.sDiscountAmt = RoundMoney(Round(val(m_EquipRent.sDiscountPercent) * val(m_EquipRent.sSumRentDriveAmt) / 100))
         txtDiscountAmt.Text = Format_Number(m_EquipRent.sDiscountAmt)
      Else
         txtDiscountAmt.Text = ""
      End If
   Else 'If Trim(txtDiscountAmt.Text) <> "" Then
      If Len(m_EquipRent.sDiscountPercent) > 0 Then
         m_EquipRent.sDiscountPercent = ""
         m_EquipRent.sDiscountAmt = ""
         txtDiscountAmt.Text = ""
      End If
   End If
   
   Call OnReCalculateNetAmt
   
BEFORE_EXIT:
   Call UnLockFilling
   OnTxtDiscountPercentChanged = bValid
   Exit Function
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnTxtDiscountPercentChanged")
   Err.Raise gErrhandler.LastErrNo, "OnTxtDiscountPercentChanged", gErrhandler.LastErrMsg
End Function
Private Function OnTxtDiscountAmtChanged(Optional ByVal bValidate As Boolean = True) As Boolean
Call LockFilling
On Error GoTo ErrHandle
Dim dDiscountAmt As Double
Dim bValid As Boolean

   bValid = True
   If txtDiscountAmt.Text <> m_EquipRent.sDiscountAmt Then
      m_EquipRent.sDiscountPercent = ""
      m_EquipRent.sDiscountAmt = ""
      txtDiscountPercent.Text = ""
      If Len(txtDiscountAmt.Text) > 0 Then
      Dim pDiscountAmt As String
      pDiscountAmt = RoundMoney(txtDiscountAmt.Text)
         bValid = ValidateFloating(pDiscountAmt, dDiscountAmt, True, chkDiscountFlag.Caption, bValidate, bAllowZero:=False)
         If bValid Then
            m_EquipRent.sDiscountAmt = RoundMoney(dDiscountAmt)
            txtDiscountAmt.Text = Format_Number(m_EquipRent.sDiscountAmt)
         End If
      End If
   End If
   
   Call OnReCalculateNetAmt

BEFORE_EXIT:
   Call UnLockFilling
   OnTxtDiscountAmtChanged = bValid
   Exit Function
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnTxtDiscountAmtChanged")
   Err.Raise gErrhandler.LastErrNo, "OnTxtDiscountAmtChanged", gErrhandler.LastErrMsg
End Function
Private Sub chkDiscountFlag_Click()
If IsFilling Then Exit Sub
On Error GoTo ErrHandle
   Call OnChkDiscountFlagChanged
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkDiscountFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDiscountPercent_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If (mMode = Add Or mMode = edit) And KeyAscii = 13 Then
      Call OnTxtDiscountPercentChanged
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDiscountPercent_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDiscountPercent_LostFocus()
On Error GoTo ErrHandle
   If (mMode = Add Or mMode = edit) Then
      Call OnTxtDiscountPercentChanged(bValidate:=False)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDiscountPercent_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDiscountAmt_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If (mMode = Add Or mMode = edit) And KeyAscii = 13 Then
      Call OnTxtDiscountAmtChanged
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDiscountAmt_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDiscountAmt_LostFocus()
On Error GoTo ErrHandle
   If (mMode = Add Or mMode = edit) Then
     ' Call OnTxtDiscountAmtChanged(bValidate:=False)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDiscountAmt_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub






Private Sub OnChkBailFlagChanged()
   If chkBailFlag.value = vbChecked Then
      EnabledControl txtBailPercent
      EnabledControl txtBailAmt
   Else
      txtBailPercent.Text = ""
      txtBailAmt.Text = ""
      DisabledControl txtBailPercent
      DisabledControl txtBailAmt
   End If
End Sub
Private Function OnTxtBailPercentChanged(Optional ByVal bValidate As Boolean = True) As Boolean
Call LockFilling
On Error GoTo ErrHandle
Dim dPercent As Double
Dim bValid As Boolean

   bValid = True
   
   
   If Len(txtBailPercent.Text) > 0 Then
      m_EquipRent.sBailPercent = ""
      m_EquipRent.sBailAmt = ""
      bValid = ValidateFloating(txtBailPercent.Text, dPercent, True, chkBailFlag.Caption, bValidate, 1, 100, bAllowZero:=False)
      If bValid And (Len(m_EquipRent.sNetRentAmt) > 0 Or Len(txtNetRentAmt.Text) > 0) Then
        
         m_EquipRent.sBailPercent = RoundPercent(dPercent)
         m_EquipRent.sBailAmt = RoundMoney(val(m_EquipRent.sSumRentDriveAmt) * val(m_EquipRent.sBailPercent) / 100#)
         'txtBailAmt.Text = FormatInputMoney(m_EquipRent.sBailAmt)
         txtBailAmt.Text = Format_Number(m_EquipRent.sBailAmt)
      Else
         txtBailAmt.Text = ""
      End If
   Else
      If Len(m_EquipRent.sBailPercent) > 0 Then
         m_EquipRent.sBailPercent = ""
         m_EquipRent.sBailAmt = ""
         txtBailAmt.Text = ""
      End If
   End If
   

   
   
   Call OnReCalculateNetAmt
   
BEFORE_EXIT:
   Call UnLockFilling
   OnTxtBailPercentChanged = bValid
   Exit Function
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnTxtBailPercentChanged")
   Err.Raise gErrhandler.LastErrNo, "OnTxtBailPercentChanged", gErrhandler.LastErrMsg
End Function
Private Function OnTxtBailAmtChanged(Optional ByVal bValidate As Boolean = True) As Boolean
Call LockFilling
On Error GoTo ErrHandle
Dim dBailAmt As Double
Dim bValid As Boolean

   bValid = True
   If txtBailAmt.Text <> m_EquipRent.sBailAmt Then
      m_EquipRent.sBailPercent = ""
      m_EquipRent.sBailAmt = ""
      txtBailPercent.Text = ""
      If Len(txtBailAmt.Text) > 0 Then
      
         bValid = ValidateFloating(RoundMoney(txtBailAmt.Text), dBailAmt, True, chkBailFlag.Caption, bValidate, bAllowZero:=False)
         If bValid Then
            m_EquipRent.sBailAmt = RoundMoney(dBailAmt)
            txtBailAmt.Text = FormatInputMoney(m_EquipRent.sBailAmt)
         End If
      End If
   End If
   
   Call OnReCalculateNetAmt

BEFORE_EXIT:
   Call UnLockFilling
   OnTxtBailAmtChanged = bValid
   Exit Function
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "OnTxtDiscountAmtChanged")
   Err.Raise gErrhandler.LastErrNo, "OnTxtDiscountAmtChanged", gErrhandler.LastErrMsg
End Function
Private Sub chkBailFlag_Click()
If IsFilling Then Exit Sub
On Error GoTo ErrHandle

   If chkBailFlag.value = vbChecked Then
      EnabledControl txtBailPercent
      EnabledControl txtBailAmt
   Else
      txtBailPercent.Text = ""
      txtBailAmt.Text = ""
      DisabledControl txtBailPercent
      DisabledControl txtBailAmt
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkBailFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtBailPercent_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If (mMode = Add Or mMode = edit) And KeyAscii = 13 Then
      Call OnTxtBailPercentChanged
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBailPercent_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtBailPercent_LostFocus()
On Error GoTo ErrHandle
   If (mMode = Add Or mMode = edit) Then
      Call OnTxtBailPercentChanged(bValidate:=False)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBailPercent_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtBailAmt_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If (mMode = Add Or mMode = edit) And KeyAscii = 13 Then
      Call OnTxtBailAmtChanged
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBailAmt_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtBailAmt_LostFocus()
On Error GoTo ErrHandle
   If (mMode = Add Or mMode = edit) Then
    '  Call OnTxtBailAmtChanged(bValidate:=False)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBailAmt_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub OnCboRenterTypeChanged()
Dim sRenterType As String
Dim EquipCount As Long
Dim i As Long
   sRenterType = GetCboRenterTypeCode
   EquipCount = m_EquipRent.nEquip
      
   If mMode = Add Or mMode = edit Then
      If EquipCount > 0 Then
         If sRenterType = RENTER_TYPE_CODE_A Then
            For i = 0 To EquipCount - 1
               With m_EquipRent.aEquip(i)
                  If .sWorkTypeCode = "O" Then
                     .sWorkTypeCode = ""
                  End If
               End With
            Next
         Else
            For i = 0 To EquipCount - 1
               With m_EquipRent.aEquip(i)
                     .sWorkTypeCode = "O"
               End With
            Next
         End If
         m_arrEquip.Clear
         For i = 0 To m_EquipRent.nEquip - 1
             Call AddGrdEquip(m_EquipRent.aEquip(i), True)
         Next
         Call RebindGrdEquip
         Call OnGrdEquipRowChanged
      End If
   
      If sRenterType = RENTER_TYPE_CODE_A Then
         mskEquipWorkOrg.Visible = True
         cmdEquipWorkOrg.Visible = True
         txtEquipWorkOrgName.Visible = True
         txtEquipWorkPlace.Visible = False
      Else
         txtEquipWorkPlace.Visible = True
         mskEquipWorkOrg.Visible = False
         cmdEquipWorkOrg.Visible = False
         txtEquipWorkOrgName.Visible = False
      End If
      
      If sRenterType = RENTER_TYPE_CODE_A Then
         Call SetCboEquipWorkTypeCode("")
      Else
         Call SetCboEquipWorkTypeCode("O")
      End If
   End If
   
   If sRenterType = RENTER_TYPE_CODE_A Then
      Call InitCboEquipWorkType
      EnabledControl cboRentMoneyType
      If cboRentMoneyType.ListCount > 0 Then cboRentMoneyType.Text = "คลังจังหวัด"
   Else
      Call InitCboEquipWorkType
      Call SetCboRentMoneyType("")
      Call SetCboEquipWorkTypeCode("O")
      DisabledControl cboRentMoneyType
   End If

   Call OnCboRentMoneyTypeChanged
   

   
End Sub

Private Sub InitCboEquipWorkType()
On Error GoTo ErrHandle
Dim i As Long
   cboEquipWorkType.Clear
   txtEquipWorkTypeName.Text = ""
   
   If cboRenterType.Text <> RENTER_TYPE_DESC_A Then
      For i = 0 To m_nWorkType - 1
         cboEquipWorkType.AddItem m_aWorkType(i).sWorkTypeCode
      Next
   Else
      For i = 0 To m_nWorkType - 1
         If m_aWorkType(i).sWorkTypeCode = "W" Or m_aWorkType(i).sWorkTypeCode = "C" Or m_aWorkType(i).sWorkTypeCode = "V" Then
            cboEquipWorkType.AddItem m_aWorkType(i).sWorkTypeCode
         End If
      Next
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCboEquipWorkType")
   Err.Raise gErrhandler.LastErrNo, "InitCboEquipWorkType", gErrhandler.LastErrMsg
End Sub
Private Sub cboRenterType_Click()
If IsFilling Then Exit Sub
Call LockFilling
On Error GoTo ErrHandle
   Call OnCboRenterTypeChanged
      
   txtRenterCode.Text = ""
   m_EquipRent.sRenterCode = ""
   m_EquipRent.sRenterTitleName = ""
   m_EquipRent.sRenterFirstName = ""
   m_EquipRent.sRenterLastName = ""
   txtRenterName.Text = ""
   
BEFORE_EXIT:
   On Error Resume Next
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub OnCboRentMoneyTypeChanged()
Dim sRentMoneyType As String
   sRentMoneyType = GetCboRentMoneyType
   Select Case sRentMoneyType
      Case RENT_MONEY_TYPE_P
         EnabledControl txtRentMoneyName
      Case Else
         txtRentMoneyName.Text = ""
         DisabledControl txtRentMoneyName
   End Select
End Sub
Private Sub cboRentMoneyType_Click()
If IsFilling Then Exit Sub
Call LockFilling
On Error GoTo ErrHandle
   Call OnCboRentMoneyTypeChanged
BEFORE_EXIT:
   On Error Resume Next
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRentMoneyType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Function Cpy_EquipRent(pEquipRent As tEquipRentInfo)
On Error GoTo ErrHandle
Dim i As Long
Dim nEquip As Long
   nEquip = m_EquipRent.nEquip
   m_EquipRent.nEquip = m_EquipRent.nEquip + pEquipRent.nEquip
   ReDim Preserve m_EquipRent.aEquip(0 To m_EquipRent.nEquip - 1)
   
   For i = 0 To pEquipRent.nEquip - 1
      m_EquipRent.aEquip(nEquip + i) = pEquipRent.aEquip(i)
   Next i

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cpy_EquipRent")
   Err.Raise gErrhandler.LastErrNo, "Cpy_EquipRent", gErrhandler.LastErrMsg
End Function



Private Sub cmdEquipAct_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Dim k As Long
   Dim i As Long
   Dim tmpArray As CgrdArray
   Set mFrmEMSS201_3 = New frmEMSS201_3
   
   Select Case Index
      Case 0   'Copy

         Call OnCmdDocNoClick(True)
         
      Case 1   'Add
         If val(chkGather.value) <> 0 Then
            
            Call CopyDataToGatherArray
            Call CloneCGridArray(m_arrGather, tmpArray)

            Set mFrmEMSS201_3.pArrayEquip = tmpArray

            mFrmEMSS201_3.pBudgetYear = txtBudgetYear.Text
            mFrmEMSS201_3.pSetQty = txtSetQuantity.Text
            mFrmEMSS201_3.pEquipWorkType = cboEquipWorkType.listIndex
            mFrmEMSS201_3.pEquipOrgCode = mskEquipWorkOrg.Text
            mFrmEMSS201_3.pEquipTransoprt = txtEquipTransport.Text

            Load mFrmEMSS201_3
            Call Openform_Child(mFrmEMSS201_3)
         Else
            grdEquip.row = grdEquip.ItemCount
            Call InitCboEquipWorkType
            Call ClearEquipInfo
            Call SetSubMode(Add)
            Call SetCboEquipRentTypeCode(EQUIP_RENT_TYPE_YEARLY)
            mLock.UnlockUI
            mskEquipDohNo.SetFocus
         End If
      Case 2   'Edit
         Call SetSubMode(edit)
         Call InitCboEquipWorkType
         Call SetCboEquipWorkTypeCode(m_EquipRent.aEquip(grdEquip.row - 1).sWorkTypeCode)
         If val(chkGather.value) <> 0 Then
            mskDate(CONST_MSK_CON_EFF_DATE).Enabled = False
            mskDate(CONST_MSK_CON_END_DATE).Enabled = False
            cmdDate(CONST_MSK_CON_EFF_DATE).Enabled = False
            cmdDate(CONST_MSK_CON_END_DATE).Enabled = False
            txtEquipRentTime(0).Locked = True
            txtEquipRentTime(1).Locked = True
            cboEquipRentType.Enabled = False
         End If
         
         mLock.UnlockUI
         If mskEquipDohNo.Enabled Then mskEquipDohNo.SetFocus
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

   Call ChkModecboRenterType
   
  ' If Index = 1 Then cboRenterType.enabled = False
   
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

Private Sub OnCalCurrentRentFormRentTime()
On Error GoTo ErrHandle

Dim sConEffDate As String
Dim sRentTypeCode As String
Dim sRenterTypeCode As String
Dim sFlagRateDoh As String
   
   sConEffDate = DateDMY2YMD(mskDate(CONST_MSK_CON_EFF_DATE).Text)
   sRentTypeCode = GetCboEquipRentTypeCode
   sRenterTypeCode = GetCboRenterTypeCode
   sFlagRateDoh = GetFlagRateDoh(sRenterTypeCode)
   If Len(m_tmpEquipInfo.sDohId) And Len(sConEffDate) > 0 And Len(sConEffDate) > 0 And Len(sFlagRateDoh) > 0 Then
      If Not E2_GetCurrRentRate(m_tmpEquipInfo, sConEffDate, sRentTypeCode, sFlagRateDoh) Then
         mLock.UnlockUI
         mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      Call FillEquipInfo_RentRate
   End If

   'Call OnReCalculateConEndDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCalCurrentRentFormRentTime")
   Err.Raise gErrhandler.LastErrNo, "OnCalCurrentRentFormRentTime", gErrhandler.LastErrMsg
End Sub

Private Function ValidateSameBudgetYear(ByVal sStartDate As String, ByVal sEndDate As String) As Boolean
   ValidateSameBudgetYear = True
   
   Dim lStartYear As Long
   Dim lEndYear As Long
   Dim lStartMonth As Long
   Dim lEndMonth As Long
   
   sStartDate = DateDMY2YMD(sStartDate)
   lStartYear = val(Left$(sStartDate, 4))
   lStartMonth = val(Mid(sStartDate, 6, 2))
   sEndDate = DateDMY2YMD(sEndDate)
   lEndYear = val(Left$(sEndDate, 4))
   lEndMonth = val(Mid(sEndDate, 6, 2))
   
   If lStartYear = lEndYear Then
      If lStartMonth <= 9 And lEndMonth > 9 Then
         ValidateSameBudgetYear = False
         Exit Function
      End If
   ElseIf lStartYear < lEndYear Then
      If lStartMonth <= 9 Then
         ValidateSameBudgetYear = False
         Exit Function
      Else
         If lEndYear > lStartYear + 1 Then
            ValidateSameBudgetYear = False
            Exit Function
         Else
            If lEndMonth > 9 Then
               ValidateSameBudgetYear = False
               Exit Function
            End If
         End If
      End If
   End If
   
   ValidateSameBudgetYear = True
End Function

Private Function OnCmdEquipSaveClick() As Boolean
On Error GoTo ErrHandle
Dim sRenterType As String
Dim sRentTypeCode As String
Dim sWorkTypeCode As String
Dim dConEffDate As Date
Dim dConEndDate As Date
Dim nMonths As Long
Dim nWeeks As Long
Dim nDays As Long
Dim nHours As Long
Dim k As Long


   If mSubMode = edit And txtEquipRentTime(0).tag <> "H" Then
'      If m_bFlagChange Then
'         'txtEquipRentTime(0).Text = "0"
'         'txtEquipRentTime(1).Text = "0"
'         Call OnMskDateConEffDateChanged(False)
'         m_bFlagChange = True
'      Else
'         mskDate(CONST_MSK_CON_END_DATE).Text = ClearMskEd(mskDate(CONST_MSK_CON_END_DATE))
'         Call OnCalCurrentRentFormRentTime
'         m_bFlagChange = False
'      End If
      OnReCalculateRentTime
      OnCalCurrentRentFormRentTime
   End If
   
   If Not Validate_Date(mskDate(CONST_MSK_CON_EFF_DATE).Text, True, , lblDate(CONST_MSK_CON_EFF_DATE).Caption, , False) Then
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONST_MSK_CON_END_DATE).Text, True, , lblDate(CONST_MSK_CON_END_DATE).Caption, , False) Then
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(CONST_MSK_CON_EFF_DATE).Text, mskDate(CONST_MSK_CON_END_DATE), lblDate(CONST_MSK_CON_EFF_DATE).Caption, lblDate(CONST_MSK_CON_END_DATE).Caption, False) Then
      mLock.UnlockUI
      mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   
   Call OnCalCurrentRentFormRentTime
   
   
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
   
   If mskDate(CONST_MSK_DOC_DATE).Text <> gConstMskDate Then
      If Not ValidateDateFromTo(mskDate(CONST_MSK_DOC_DATE).Text, mskDate(CONST_MSK_CON_EFF_DATE).Text, _
            lblDate(CONST_MSK_DOC_DATE).Caption, lblDate(CONST_MSK_CON_EFF_DATE).Caption, False, False) Then
         Call GetResMsg(0, "วันที่ต้องการเช่าต้องไม่น้อยกว่าลงวันที่สัญญาเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDate(CONST_MSK_CON_EFF_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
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
      
'   If GetBudgetYear(mskDate(CONST_MSK_CON_EFF_DATE).Text) <> GetBudgetYear(mskDate(CONST_MSK_CON_END_DATE).Text) Then
'      Call GetResMsg(0, "ช่วงวันที่เช่า ต้องอยู่ภายในปีงบประมาณเดียวกัน โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      mskDate(CONST_MSK_CON_END_DATE).SetFocus
'      GoTo BEFORE_EXIT
'   End If

   sWorkTypeCode = GetCboEquipWorkTypeCode
   If Len(sWorkTypeCode) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEquipWorkType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboEquipWorkType.SetFocus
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
            Call GetResMsg(0, "ระยะเวลาเช่าต้องไม่ต่ำกว่า 1 ปี (12 เดือน )", , vbExclamation, MSG_TITLE_EXCLAMATION)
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
   
   If Len(m_tmpEquipInfo.sRentRate) = 0 Then
      Call GetResMsg(0, "ไม่พบข้อมูลอัตราค่าเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskEquipDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtEquipSumRent.Text = "" Then Call OnReCalculateRent
   
   sRenterType = GetCboRenterTypeCode

   Select Case sRenterType
      Case RENTER_TYPE_CODE_A
         If Len(m_tmpEquipInfo.sWorkOrgId) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblEquipWorkOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskEquipWorkOrg.SetFocus
            GoTo BEFORE_EXIT
         End If
      Case Else
         m_tmpEquipInfo.sWorkPlace = txtEquipWorkPlace.Text
         If Len(m_tmpEquipInfo.sWorkPlace) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblEquipWorkOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEquipWorkPlace.SetFocus
            GoTo BEFORE_EXIT
         End If
   End Select
   
   m_tmpEquipInfo.sConEffDate = mskDate(1).Text
   m_tmpEquipInfo.sConEndDate = mskDate(2).Text
   m_tmpEquipInfo.sTransport = txtEquipTransport.Text
   
   m_tmpEquipInfo.sRentTypeCode = sRentTypeCode
   m_tmpEquipInfo.sWorkTypeCode = sWorkTypeCode
   m_tmpEquipInfo.sUseTypeCode = ""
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
   Call ChkModecboRenterType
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
   Call ChkModecboRenterType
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
   
Dim sRenterType As String
Dim msg As String

   sRenterType = GetCboRenterTypeCode
   
   Load frmEMSS201_1
   frmEMSS201_1.mskDohNo.Text = Format_Machine(m_tmpEquipInfo.sDohNo)
   Select Case GetFlagRateDoh(sRenterType)
      Case FLAG_RATE_DOH_I: frmEMSS201_1.txtFlagRateDoh.Text = "งานกรมทางหลวง"
      Case FLAG_RATE_DOH_O: frmEMSS201_1.txtFlagRateDoh.Text = "งานนอกกรมทางหลวง"
   End Select
   frmEMSS201_1.txtRateBookName.Text = m_tmpEquipInfo.sRateBookName
   frmEMSS201_1.txtRentTypeName.Text = GetEquipRentTypeName(m_tmpEquipInfo.sRentTypeCode)
   frmEMSS201_1.txtRateStepNo.Text = m_tmpEquipInfo.sRateStepNo
   
   If m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_YEARLY Then
      frmEMSS201_1.txtRentRate.Text = FormatMoney(m_tmpEquipInfo.sRentRate / 12)
   Else
      frmEMSS201_1.txtRentRate.Text = FormatMoney(m_tmpEquipInfo.sRentRate)
   End If
   
   
   If m_tmpEquipInfo.bDriveFlag Then
      
      If m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_YEARLY Then
         frmEMSS201_1.txtDriverRate.Text = FormatMoney(m_tmpEquipInfo.sDriveRate / 12)
      Else
         frmEMSS201_1.txtDriverRate.Text = FormatMoney(m_tmpEquipInfo.sDriveRate)
      End If
   Else
      frmEMSS201_1.txtDriverRate.Text = ""
   End If
   
   frmEMSS201_1.txtRateDocNo.Text = m_tmpEquipInfo.sRateDocNo
      
   If m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_HOURLY Then
      msg = "บาท/ชั่วโมง"
   ElseIf m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_DAILY Then
      msg = "บาท/วัน"
   ElseIf m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_MONTHLY Or m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_YEARLY Then
      msg = "บาท/เดือน"
   ElseIf m_tmpEquipInfo.sRentTypeCode = EQUIP_RENT_TYPE_WEEKLY Then
      msg = "บาท/สัปดาห์"
   End If
   
   frmEMSS201_1.txtMonthRateStep.Text = m_tmpEquipInfo.sMonthRateStep
   frmEMSS201_1.lblUnit1.Caption = msg
   frmEMSS201_1.lblUnit2.Caption = msg
   
   If m_tmpEquipInfo.sRateBookType = "5" Then
      frmEMSS201_1.txtMonthRateStep.Text = ""
      frmEMSS201_1.txtRateStepNo.Text = ""
   End If
   frmEMSS201_1.lblOT.Visible = True
   frmEMSS201_1.txtOTRate.Visible = True
   frmEMSS201_1.lblOTUnit.Visible = True
   frmEMSS201_1.txtOTRate.Text = FormatMoney(m_tmpEquipInfo.sOTRate)
'
'   frmEMSS201_1.txtOTRate.Text = m_tmpEquipInfo.sOTRate
'   If val(m_tmpEquipInfo.sOTRate) > 0 Then
'      frmEMSS201_1.lblOT.Visible = True
'      frmEMSS201_1.txtOTRate.Visible = True
'      frmEMSS201_1.lblOTUnit.Visible = True
'      frmEMSS201_1.txtOTRate.Text = FormatMoney(m_tmpEquipInfo.sOTRate)
'   Else
'      frmEMSS201_1.lblOT.Visible = False
'      frmEMSS201_1.txtOTRate.Visible = False
'      frmEMSS201_1.lblOTUnit.Visible = False
'   End If
   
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

   
   Dim frm As frmEMSS250
   Dim Index As Integer
   
   cmdExit.Enabled = False
   
   If dataOld Then
      Index = 0
      If stbDetailOld.Selected(1) Then
         Index = 1
      End If
      stbDetail.Visible = True
      stbDetailOld.Visible = False
      
      stbDetail.Click_Tab (Index)
      cmdAct(0).Visible = Not m_bReadOnly
      cmdAct(1).Visible = Not m_bReadOnly
      cmdAct(2).Visible = Not m_bReadOnly
      cmdAct(3).Visible = Not m_bReadOnly
      cmdDocNo.Enabled = Not m_bReadOnly
      cmdAct(4).Visible = Not m_bReadOnly
      cmdAct(5).Visible = Not m_bReadOnly
   
      cmdDate(0).Enabled = True
      cmdDate(1).Enabled = True
      cmdDate(2).Enabled = True
      cmdDate(3).Enabled = True
      cmdDate(4).Enabled = True

      cmdEquipCancel.Visible = True
      cmdEquipAct(0).Visible = True
      cmdEquipAct(1).Visible = True
      cmdEquipAct(2).Visible = True
      cmdEquipAct(3).Visible = True
         
      txtDocNo.Enabled = False
   
      cboRenterType.Enabled = False
      
      mskDate(0).Enabled = False
      Dim sDocNo As String
      sDocNo = Trim$(txtDocNo.Text)
      Dim pEquipRent As tEquipRentInfo
      If Not E2_GetEquipRent(sDocNo, RENT_TYPE_R, pEquipRent, True) Then
         GoTo BEFORE_EXIT
      End If
      If Not E2_GetEquipInstalRent(pEquipRent.sRentId, pEquipRent) Then
         GoTo BEFORE_EXIT
      End If
      Call FillEquipRent(pEquipRent, bFillDocNo:=True)
      If Not m_bReadOnly Then
         Call SetMode(Initial)
      End If
      mLock.UnlockUI
      txtDocNo.SetFocus
      
      dataOld = False
      cmdRentOld.Enabled = True
      cmdExit.Caption = "ออก"
      cmdExit.Enabled = True
      Exit Sub
   End If
   
   If flagEMSS250 Then
      Set frm = New frmEMSS250
      frm.FrmMainMenu = fMenu
      Load frm
      Call Openform_Child(frm, , True)
   End If
   
   

BEFORE_EXIT:
   Unload Me
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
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
         If m_EquipRent.sNewFlag <> "Y" Then
            Call MsgBox("ไม่สามารถแก้ไขข้อมูลได้ เนื่องจาก เป็นข้อมูลในระบบบริหารงานเช่าเดิม", vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         m_oldEquipRent = m_EquipRent
         Call SetMode(edit)
         'cboEquipWorkType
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
         
      Case 4   'PRINT
         If grdEquip.RowCount <= 0 Then
            Call GetResMsg(0, GetMsg(No_Data_Found, "รายละเอียดเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         Call OnCmdPrint
         
      Case 5   'Approve
         Dim i As Integer
         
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
Private Function ValidateGrid() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   ValidateGrid = False
   For i = 0 To m_arrEquip.ItemCount - 1
      If m_EquipRent.aEquip(i).sConEffDate = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ต้องการใช้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         grdEquip.SetFocus
         grdEquip.row = i + 1
         grdEquip.COL = 4 ' วันที่ต้องการใช้
         GoTo BEFORE_EXIT
         GoTo BEFORE_EXIT
      End If
   Next i
   ValidateGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGrid")
   Err.Raise gErrhandler.LastErrNo, "ValidateGrid", gErrhandler.LastErrMsg
End Function
Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Long
   Dim bClickConf As Boolean
   
   If mMode = Add Or mMode = edit Then
      bClickConf = False
   
      m_EquipRent.sDocNo = Trim$(txtDocNo.Text)
      If Len(m_EquipRent.sDocNo) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      m_EquipRent.sGatherFlag = IIf(val(chkGather.value) <> 0, "Y", "N")
      m_EquipRent.sBudgetYear = txtBudgetYear.Text
      m_EquipRent.sSetQuanity = txtSetQuantity.Text
      
      If Not Validate_Date_MaskEd(mskDate(CONST_MSK_DOC_DATE), lblDate(CONST_MSK_DOC_DATE)) Then
         mLock.UnlockUI
         mskDate(CONST_MSK_DOC_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      m_EquipRent.sDocDate = DateDMY2YMD(mskDate(CONST_MSK_DOC_DATE).Text)
      
      m_EquipRent.sRenterType = GetCboRenterTypeCode
      If Len(m_EquipRent.sRenterType) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblRenterType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Len(m_EquipRent.sRenterID) = 0 Then
         If Len(txtRenterCode.Text) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblRenterType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtRenterCode.SetFocus
            GoTo BEFORE_EXIT
         End If
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRenterType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRenterCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If mSubMode <> Initial Then
         stbDetail.Selected(0) = True
         If Not OnCmdEquipSaveClick Then
            GoTo BEFORE_EXIT
         End If
      End If
      If m_EquipRent.nEquip <= 0 Then
         Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         stbDetail.Selected(0) = True
         GoTo BEFORE_EXIT
      End If
      
      m_EquipRent.sREMARK = txtRemark.Text
      m_EquipRent.sRentMoneyType = GetCboRentMoneyType
      m_EquipRent.sRentMoneyName = txtRentMoneyName.Text
      m_EquipRent.sInstalType = GetCboInstalType
      m_EquipRent.sRentKeepDay = IIf(val(chkAdjInstalNo(ADJ_INSTAL_YES).value) <> 0, "1", "0")
      
      If m_EquipRent.sRenterType = RENTER_TYPE_CODE_A Then
         If Len(m_EquipRent.sRentMoneyType) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblRentMoneyType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(1) = True
            cboRentMoneyType.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
'      If m_EquipRent.sRentMoneyType = RENT_MONEY_TYPE_P Then
'         If Len(m_EquipRent.sRentMoneyName) = 0 Then
'            Call GetResMsg(0, GetMsg(Missing_Data, lblRentMoneyName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            stbDetail.Selected(1) = True
'            txtRentMoneyName.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'      End If
      
      If Len(m_EquipRent.sInstalType) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblInstalType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         cboInstalType.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If chkDiscountFlag.value = vbChecked Then
         If Trim$(txtDiscountPercent.Text) <> "" Then
            If Not OnTxtDiscountPercentChanged Then
               mLock.UnlockUI
               stbDetail.Selected(1) = True
               txtDiscountPercent.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If val(txtDiscountPercent.Text) > 100 Then
            Call GetResMsg(0, chkDiscountFlag.Caption & " ต้องไม่มากกว่า 100", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(1) = True
            txtDiscountPercent.SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(txtDiscountPercent.Text) = 0 Then
            If Not OnTxtDiscountAmtChanged Then
               mLock.UnlockUI
               stbDetail.Selected(1) = True
               txtDiscountAmt.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Len(m_EquipRent.sDiscountAmt) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, chkDiscountFlag.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(1) = True
            txtDiscountAmt.SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(m_EquipRent.sDiscountAmt) <= 0 Then
            Call GetResMsg(0, chkDiscountFlag.Caption & " ต้องมากกว่า 0", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(1) = True
            txtDiscountAmt.SetFocus
         End If
         
         m_EquipRent.bDiscountFlag = IIf(val(chkDiscountFlag.value) > 0, True, False)
         m_EquipRent.sDiscountAmt = Format_Number(txtDiscountAmt.Text, , False)
         m_EquipRent.sDiscountPercent = txtDiscountPercent.Text
      Else
         m_EquipRent.bDiscountFlag = True
      End If
      
      If chkBailFlag.value = vbChecked Then
         If Trim$(txtBailPercent.Text) <> "" Then
            If Not OnTxtBailPercentChanged Then
               mLock.UnlockUI
               stbDetail.Selected(1) = True
               txtBailPercent.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Not OnTxtBailAmtChanged Then
            mLock.UnlockUI
            stbDetail.Selected(1) = True
            txtBailAmt.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Len(m_EquipRent.sBailAmt) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, chkBailFlag.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(1) = True
            txtBailAmt.SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(m_EquipRent.sBailAmt) <= 0 Then
            Call GetResMsg(0, chkBailFlag.Caption & " ต้องมากกว่า 0", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(1) = True
            txtBailAmt.SetFocus
            GoTo BEFORE_EXIT
         End If
         'm_EquipRent.bBailFlag = False
         
         m_EquipRent.bBailFlag = IIf(val(chkBailFlag.value) > 0, True, False)
         m_EquipRent.sBailAmt = Format_Number(txtBailAmt.Text, , False)
         m_EquipRent.sBailPercent = txtBailPercent.Text
      Else
         m_EquipRent.bBailFlag = False
         m_EquipRent.sBailAmt = "0.00"
         m_EquipRent.sBailPercent = "0.00"
      End If
      
      m_EquipRent.sSignRenterName = txtSignRenterName.Text
      m_EquipRent.sSignRenterPos = txtSignRenterPos.Text
      
      If Trim$(txtSignRenterName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblSignRenterName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         If txtSignRenterName.Enabled Then txtSignRenterName.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtSignRenterPos.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblSignRenterPos.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         txtSignRenterPos.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Date_MaskEd(mskDate(CONST_MSK_SIGN_RENTER_DATE), lblDate(CONST_MSK_SIGN_RENTER_DATE), True) Then
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         Call stbDetail.Click_Tab(1)
         mskDate(CONST_MSK_SIGN_RENTER_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      m_EquipRent.sSignRenterDate = DateDMY2YMD(mskDate(CONST_MSK_SIGN_RENTER_DATE).Text)
   
      m_EquipRent.sSignLessorName = cboSignLessorName.Text
      m_EquipRent.sSignLessorPos = txtSignLessorPos.Text
      
      If Trim$(cboSignLessorName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblSignLessorName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
         cboSignLessorName.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtSignLessorPos.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblSignLessorPos.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(1)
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
                                lblDate(CONST_MSK_DOC_DATE), lblDate(CONST_MSK_SIGN_RENTER_DATE) & " (ผู้เช่า)", False, False) Then
         Call GetResMsg(0, "วันที่ (ผู้เช่า) ต้องไม่น้อยกว่าลงวันที่สัญญาเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         mskDate(CONST_MSK_SIGN_RENTER_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateDateFromTo(mskDate(CONST_MSK_DOC_DATE).Text, mskDate(CONST_MSK_SIGN_LESSOR_DATE), _
                                lblDate(CONST_MSK_DOC_DATE), lblDate(CONST_MSK_SIGN_LESSOR_DATE) & " (ผู้ให้เช่า)", False, False) Then
         Call GetResMsg(0, "วันที่ (ผู้ให้เช่า) ต้องไม่น้อยกว่าลงวันที่สัญญาเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         mskDate(CONST_MSK_SIGN_LESSOR_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
'
'Private Const CONST_EQUIP_CON_EFF_DATE = 3      'วันที่ต้องการใช้
'Private Const CONST_EQUIP_CON_END_DATE = 4

      Dim sumrent As Double
      sumrent = 0
      
      For i = 0 To m_arrEquip.ItemCount - 1
      
         sumrent = sumrent + CDbl(UnFormat_Number(m_EquipRent.sRentAmt))
         
         If Not Validate_Date(m_EquipRent.aEquip(i).sConEffDate, True, , grdEquip.Columns(CONST_EQUIP_CON_EFF_DATE + 1).Caption, , False) Then
            mLock.UnlockUI
            stbDetail.Click_Tab (0)
            grdEquip.SetFocus
            grdEquip.row = i + 1
            GoTo BEFORE_EXIT
         End If
         
         If Not Validate_Date(m_EquipRent.aEquip(i).sConEndDate, True, , grdEquip.Columns(CONST_EQUIP_CON_END_DATE + 1).Caption, , False) Then
            mLock.UnlockUI
            stbDetail.Click_Tab (0)
            grdEquip.SetFocus
            grdEquip.row = i + 1
            GoTo BEFORE_EXIT
         End If
         
         
         If Not ValidateDateFromTo(mskDate(CONST_MSK_DOC_DATE).Text, m_EquipRent.aEquip(i).sConEffDate, _
               lblDate(CONST_MSK_DOC_DATE).Caption, lblDate(CONST_MSK_CON_EFF_DATE).Caption, False, False) Then
               
            Call GetResMsg(0, "วันที่ต้องการเช่าต้องไม่น้อยกว่าลงวันที่สัญญาเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Click_Tab (0)
            grdEquip.SetFocus
            grdEquip.row = i + 1
            GoTo BEFORE_EXIT
         End If
         
         If Not bClickConf Then
            If Not ValidateSameBudgetYear(m_EquipRent.aEquip(i).sConEffDate, m_EquipRent.aEquip(i).sConEndDate) Then
               If MsgBox("รายการเครื่องจักรกล มีรายการที่เป็นสัญญาเช่าข้ามปีงบประมาณ ต้องการบันทึกหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
                  mLock.UnlockUI
                  stbDetail.Click_Tab (0)
                  grdEquip.SetFocus
                  grdEquip.row = i + 1
                  GoTo BEFORE_EXIT
               Else
                  bClickConf = True
               End If
            End If
         End If
      Next i
      
      If sumrent = 0 Then
         If MsgBox("ค่าเช่า รวมทั้งสิ้นมีค่าเท่ากับ 0 ต้องการบันทึกหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      m_EquipRent.sSignLessorDate = DateDMY2YMD(mskDate(CONST_MSK_SIGN_LESSOR_DATE).Text)
      
      'Insert/Update
      m_EquipRent.sFlagForDohOrg = GetFlagForDohOrg(m_EquipRent.sRenterType)
      m_EquipRent.sFlagRateDoh = GetFlagRateDoh(m_EquipRent.sRenterType)
      m_EquipRent.sFlagConsign = GetFlagConsign(m_EquipRent.sRenterType)
      m_EquipRent.sFlagAppr = FLAG_APPR_O
      
      If Not ValidateGrid Then GoTo BEFORE_EXIT
      If Not E2_InsEquipRent(m_EquipRent, RENT_TYPE_R) Then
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
         Call GetResMsg(0, "กรุณาเลือกให้เช่า/ไม่ให้เช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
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
   If Not E2_GetEquipRent(sDocNo, RENT_TYPE_R, pEquipRent) Then
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not E2_GetEquipInstalRent(pEquipRent.sRentId, pEquipRent) Then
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
   If Not mLock Is Nothing Then mLock.UnlockUI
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


