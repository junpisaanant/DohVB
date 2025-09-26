VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS742 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS742.frx":0000
   ClientHeight    =   7005
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10470
      TabIndex        =   4
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยืนยันการรับคืน"
      Height          =   300
      Index           =   0
      Left            =   150
      TabIndex        =   71
      Top             =   6600
      Width           =   1800
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   45
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9210
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1605
         _ExtentX        =   2831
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   6450
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1620
         _ExtentX        =   2858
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
         Left            =   3330
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1605
         _ExtentX        =   2831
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   720
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   6060
         Width           =   1620
         _ExtentX        =   2858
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
      Begin VB.Frame fraHead 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   2055
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   11415
         Begin VB.Frame fraF104 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ใบเบิกจ่ายอะไหล่"
            Height          =   1995
            Left            =   8040
            TabIndex        =   52
            Top             =   0
            Width           =   3255
            Begin GridEX20.GridEX grdData2 
               Height          =   1620
               Left            =   120
               TabIndex        =   53
               Top             =   240
               Width           =   3000
               _ExtentX        =   5292
               _ExtentY        =   2858
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               MethodHoldFields=   -1  'True
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               IntProp2        =   0
               IntProp7        =   0
               ColumnsCount    =   2
               Column(1)       =   "frmEMSS742.frx":0005
               Column(2)       =   "frmEMSS742.frx":00CD
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmEMSS742.frx":0171
               FormatStyle(2)  =   "frmEMSS742.frx":0251
               FormatStyle(3)  =   "frmEMSS742.frx":03AD
               FormatStyle(4)  =   "frmEMSS742.frx":045D
               FormatStyle(5)  =   "frmEMSS742.frx":0511
               FormatStyle(6)  =   "frmEMSS742.frx":05E9
               ImageCount      =   0
               PrinterProperties=   "frmEMSS742.frx":06A1
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   7530
            Style           =   1  'Graphical
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5130
            Style           =   1  'Graphical
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   2730
            Style           =   1  'Graphical
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1110
            TabIndex        =   24
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtFromSection 
            Height          =   315
            Left            =   1110
            TabIndex        =   25
            Top             =   615
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1110
            TabIndex        =   26
            Top             =   990
            Width           =   6750
            _ExtentX        =   11906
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   3960
            TabIndex        =   29
            Top             =   240
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   6360
            TabIndex        =   31
            Top             =   240
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtToSection 
            Height          =   315
            Left            =   3960
            TabIndex        =   32
            Top             =   615
            Width           =   2055
            _ExtentX        =   3625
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
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   255
            Left            =   -90
            TabIndex        =   23
            Top             =   990
            Width           =   1095
         End
         Begin VB.Label lblToUser 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3675
            TabIndex        =   22
            Top             =   615
            Width           =   180
         End
         Begin VB.Label lblFromOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จาก"
            Height          =   195
            Left            =   735
            TabIndex        =   21
            Top             =   615
            Width           =   270
         End
         Begin VB.Label lblReturnDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับคืน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5580
            TabIndex        =   20
            Top             =   270
            Width           =   735
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3090
            TabIndex        =   19
            Top             =   270
            Width           =   840
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   -90
            TabIndex        =   18
            Top             =   270
            Width           =   1095
         End
      End
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   2400
         Width           =   7965
         _ExtentX        =   14049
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
      Begin VB.Frame fra1 
         BackColor       =   &H00E8EFE0&
         Height          =   3255
         Left            =   120
         TabIndex        =   12
         Top             =   2760
         Width           =   11415
         Begin VB.CommandButton cmdDeleteItem 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   50
            Top             =   2760
            Width           =   1245
         End
         Begin VB.CommandButton cmdEditItem 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   49
            Top             =   2400
            Width           =   1245
         End
         Begin VB.CommandButton cmdAddItem 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   48
            Top             =   2040
            Width           =   1245
         End
         Begin VB.CommandButton cmdMake 
            Caption         =   "..."
            Height          =   300
            Left            =   2445
            Style           =   1  'Graphical
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   2047
            Width           =   315
         End
         Begin VB.CommandButton cmdPart 
            Caption         =   "..."
            Height          =   300
            Left            =   2445
            Style           =   1  'Graphical
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   2407
            Width           =   315
         End
         Begin GridEX20.GridEX grdData 
            Height          =   1755
            Left            =   120
            TabIndex        =   33
            Top             =   150
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   3096
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS742.frx":0879
            Column(2)       =   "frmEMSS742.frx":0941
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS742.frx":09E5
            FormatStyle(2)  =   "frmEMSS742.frx":0AC5
            FormatStyle(3)  =   "frmEMSS742.frx":0C21
            FormatStyle(4)  =   "frmEMSS742.frx":0CD1
            FormatStyle(5)  =   "frmEMSS742.frx":0D85
            FormatStyle(6)  =   "frmEMSS742.frx":0E5D
            ImageCount      =   0
            PrinterProperties=   "frmEMSS742.frx":0F15
         End
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1200
            TabIndex        =   39
            Top             =   2040
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtPartCode 
            Height          =   315
            Left            =   1200
            TabIndex        =   40
            Top             =   2400
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtUnit 
            Height          =   315
            Left            =   1200
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   2760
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   6240
            TabIndex        =   44
            Top             =   2760
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtPartTypeCode 
            Height          =   315
            Left            =   6240
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   2040
            Width           =   975
            _ExtentX        =   1720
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
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   2800
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   2040
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtPartName 
            Height          =   315
            Left            =   2800
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   2400
            Width           =   3135
            _ExtentX        =   5530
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
         Begin EMS.SmartTextBox txtPartTypeName 
            Height          =   315
            Left            =   7280
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   2040
            Width           =   2535
            _ExtentX        =   4471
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
         Begin EMS.SmartTextBox txtFillIn 
            Height          =   315
            Left            =   3700
            TabIndex        =   72
            Top             =   2760
            Width           =   1155
            _ExtentX        =   2037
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
         Begin VB.CommandButton cmdCancelItem 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   74
            Top             =   2400
            Width           =   1245
         End
         Begin VB.CommandButton cmdSaveItem 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   75
            Top             =   2040
            Width           =   1245
         End
         Begin VB.Label lblContainer 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บรรจุใน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3030
            TabIndex        =   73
            Top             =   2790
            Width           =   585
         End
         Begin VB.Label lblPartType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทพัสดุ"
            Height          =   195
            Left            =   5040
            TabIndex        =   38
            Top             =   2070
            Width           =   1155
         End
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5670
            TabIndex        =   37
            Top             =   2790
            Width           =   495
         End
         Begin VB.Label lblUnit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            Height          =   195
            Left            =   450
            TabIndex        =   36
            Top             =   2760
            Width           =   645
         End
         Begin VB.Label lblPart 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   35
            Top             =   2400
            Width           =   960
         End
         Begin VB.Label lblMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   34
            Top             =   2040
            Width           =   585
         End
      End
      Begin VB.Frame fra2 
         BackColor       =   &H00E8EFE0&
         Height          =   3255
         Left            =   120
         TabIndex        =   13
         Top             =   2760
         Width           =   11415
         Begin VB.Frame fraSender 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้จัดส่ง"
            ForeColor       =   &H00000000&
            Height          =   1455
            Left            =   210
            TabIndex        =   61
            Top             =   1200
            Width           =   5400
            Begin EMS.ComboSelect cboSendName 
               Height          =   315
               Left            =   180
               TabIndex        =   77
               Top             =   330
               Width           =   2895
               _ExtentX        =   5106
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
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   4950
               Style           =   1  'Graphical
               TabIndex        =   62
               TabStop         =   0   'False
               Top             =   367
               Width           =   315
            End
            Begin EMS.SmartTextBox txtSendPosition 
               Height          =   315
               Left            =   885
               TabIndex        =   63
               Top             =   840
               Width           =   2205
               _ExtentX        =   3889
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
               Index           =   3
               Left            =   3840
               TabIndex        =   64
               Top             =   360
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Index           =   2
               Left            =   3315
               TabIndex        =   66
               Top             =   390
               Width           =   480
            End
            Begin VB.Label lblSendPosition 
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   315
               Left            =   210
               TabIndex        =   65
               Top             =   840
               Width           =   615
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   8910
            Style           =   1  'Graphical
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   360
            Width           =   300
         End
         Begin VB.Frame fraReceiver 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้รับ"
            ForeColor       =   &H00FF0000&
            Height          =   1455
            Left            =   5760
            TabIndex        =   54
            Top             =   1200
            Width           =   5415
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   4950
               Style           =   1  'Graphical
               TabIndex        =   55
               TabStop         =   0   'False
               Top             =   367
               Width           =   315
            End
            Begin EMS.SmartTextBox txtReceivePosition 
               Height          =   315
               Left            =   850
               TabIndex        =   56
               Top             =   840
               Width           =   2200
               _ExtentX        =   3889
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
               Left            =   3840
               TabIndex        =   57
               Top             =   360
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboReceiveName 
               Height          =   315
               Left            =   150
               TabIndex        =   78
               Top             =   330
               Width           =   2900
               _ExtentX        =   5106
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
            Begin VB.Label lblReceivePosition 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   210
               TabIndex        =   59
               Top             =   840
               Width           =   600
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   195
               Index           =   1
               Left            =   3285
               TabIndex        =   58
               Top             =   390
               Width           =   480
            End
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   7620
            TabIndex        =   67
            Top             =   360
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSendBy 
            Height          =   315
            Left            =   1200
            TabIndex        =   68
            Top             =   360
            Width           =   5415
            _ExtentX        =   9551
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ส่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   7095
            TabIndex        =   70
            Top             =   390
            Width           =   480
         End
         Begin VB.Label lblSendBy 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ส่งไปโดย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   69
            Top             =   360
            Width           =   645
         End
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8400
         TabIndex        =   79
         Top             =   2430
         Width           =   555
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   17
         Top             =   6060
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8130
         TabIndex        =   16
         Top             =   6060
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Index           =   0
         Left            =   2460
         TabIndex        =   15
         Top             =   6060
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   6060
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   2010
      TabIndex        =   0
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3150
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4290
      TabIndex        =   2
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9330
      TabIndex        =   3
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10470
      TabIndex        =   76
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateDoc 
      Caption         =   "ยกเลิกการรับคืน"
      Height          =   300
      Index           =   1
      Left            =   150
      TabIndex        =   80
      Top             =   6600
      Width           =   1800
   End
End
Attribute VB_Name = "frmEMSS742"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS742"
Private Const FORM_TITLE = "การรับคืนซากอะไหล่"
Private Const SCREEN_ID = "EMSS742"

Private Const CONST_1_COL_COUNT = 12
Private Const CONST_2_COL_COUNT = 3

Private Const CONST_SEQUENCE = 0
Private Const CONST_PART_ID = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_QUANTITY = 4
Private Const CONST_UNIT_SHORT_NAME = 5
Private Const CONST_FILL_IN = 6
Private Const CONST_MAKE_ID = 7
Private Const CONST_MAKE_CODE = 8
Private Const CONST_MAKE_NAME = 9
Private Const CONST_PART_TYPE_CODE = 10
Private Const CONST_PART_TYPE_NAME = 11

Private Const CONST_PART_REQ_ID = 0
Private Const CONST_F104_NO = 1
Private Const CONST_F104_DATE = 2

Private Const CONST_RETURN_TYPE_D = "D"         'ซากอะไหล่

Private Const CONST_STATUS_O = "O"          'จัดทำเอกสาร
Private Const CONST_STATUS_S = "S"           'ส่งคลังพัสดุ
Private Const CONST_STATUS_C = "C"           'รับแล้ว

Private Const CONST_SERVICE_OPTION_E = "E"        'แก้ไข
Private Const CONST_SERVICE_OPTION_RETURN = "R"
Private Const CONST_SERVICE_OPTION_CANCEL = "C"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX
Private mCArray2 As CGrdArray
Private mCGridEx2 As CGridEX

Private mFlagPartCodeOK As Boolean

Private mFlagProcessBySystem As Boolean
Private mFlagDocNoOK As Boolean
Private mFlagApproveMode As Boolean
Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private mMakeID As String
Private mPartID As String
Private mPartReturnID As String
Private mServiceOption As String
Private mDocSTATUS As String
Private mTmpDocNo As String
Private mDocNo As String
Private mFlagFrom753 As Boolean

'###############################################
'##                                              Property                                                   ##
'###############################################

Public Property Let DocNo(value As String)
   mDocNo = value
End Property

Public Property Let FlagFrom753(value As Boolean)
   mFlagFrom753 = value
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE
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
    Call mLock.Init(Me)
    
    Me.tag = SCREEN_ID & "-" & gCurrBudgetType
    cmdUpdateDoc(0).tag = "APPROVE"
    cmdUpdateDoc(1).tag = "CANCEL-APPROVE"
    cmdEdit.tag = "EDIT"
    cmdSearch.tag = "SEARCH"
    cmdDocNo.tag = "SEARCH"
    cmdPrint.tag = "PRINT"
    Call InitForm_Style(Me)

   
   Call InitGrid
   Call InitGrid2
   Call SetInitControlProperty
   Call SetTabIndex
   Call InitData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set frmEMSS742 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MySeachClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS851
   Dim clsMake As clsMake
   
   Set frm = New frmEMSS851
   mFlagProcessBySystem = True
   
   frm.show vbModal, Me
   
   If frm.gConfirm Then
      Set clsMake = frm.gClsMake
      mMakeID = clsMake.MakeID
      txtMakeCode.Text = clsMake.MakeCode
      txtMakeName.Text = clsMake.MakeName
   End If
   
   Unload frm
   mFlagProcessBySystem = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPart_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS831
   Dim clsPart As clsPart
   
   Set frm = New frmEMSS831
   mFlagProcessBySystem = True
   
   If mMakeID <> "" Then
      frm.gMakeCode = txtMakeCode.Text
   End If
   
   frm.gPartTypeCode = "11"
   frm.gRegisterdPart = True
   frm.show vbModal, Me
   
   If frm.gConfirm Then
      Set clsPart = frm.gClsPart
      mMakeID = clsPart.MakeID
      txtMakeCode.Text = clsPart.MakeCode
      txtMakeName.Text = clsPart.MakeName
      mPartID = clsPart.PartID
      txtPartCode.Text = clsPart.PartCode
      txtPartName.Text = clsPart.PartName
      txtPartTypeCode.Text = clsPart.PartTypeCode
      txtPartTypeName.Text = clsPart.PartTypeName
      txtUnit.Text = clsPart.UnitName
   End If
   
   Unload frm
   mFlagProcessBySystem = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPart_Click")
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
   
   mMainMode = Edit
   mSubMode = Ready

   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MySeachClick
   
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long
   Dim clsReport As clsReport
   
   Set clsReport = New clsRptEMSF308
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(mPartReturnID, "PART_RETURN_ID")
   
   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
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

Private Sub cmdUpdateDoc_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mDocSTATUS
      Case CONST_STATUS_S
         mFlagApproveMode = True
         
         mMainMode = Edit
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
      Case CONST_STATUS_C
         If MsgBox(GetMsg(Confirmation, "ยกเลิกการรับคืน "), vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         mServiceOption = CONST_SERVICE_OPTION_CANCEL
         
         If Not ApproveReturn Then
            GoTo BEFORE_EXIT
         End If
         
         If Not GetReturn Then
            GoTo BEFORE_EXIT
         End If
         
         mMainMode = Ready
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
      Case Else
         GoTo BEFORE_EXIT
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateDoc_Click")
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
   
   If Not mFlagApproveMode Then
      If Not ValidateMainData Then
         GoTo BEFORE_EXIT
      End If
      
      mServiceOption = CONST_SERVICE_OPTION_E
      If Not UpdateReturn Then
         GoTo BEFORE_EXIT
      End If
      
   Else
      If Not ValidateMainData(True) Then
         GoTo BEFORE_EXIT
      End If

      mServiceOption = CONST_SERVICE_OPTION_RETURN
      
      If Not ApproveReturn Then
         GoTo BEFORE_EXIT
      End If
   
   End If
   
   If Not GetReturn Then
      GoTo BEFORE_EXIT
   End If
   
   mFlagApproveMode = False
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not mFlagApproveMode Then
      If mMainMode = Add Then
         Call ClearMainData
         mMainMode = Initial
         mSubMode = Initial
         
      ElseIf mMainMode = Edit Then
         Call ClearMainData
         If Not GetReturn Then
            GoTo BEFORE_EXIT
         End If
         mMainMode = Ready
         mSubMode = Initial
      End If
      
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
   Else
      Call ClearMainData(txtDocNo.name)
      If Not GetReturn Then
         GoTo BEFORE_EXIT
      End If
      
      mMainMode = Ready
      mSubMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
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

Private Sub cmdAddItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearSubData
   
   mSubMode = Add
   Call SetLocalMode
   If txtMakeCode.Enabled Then
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      txtMakeCode.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If Not ValidateSubData(True) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPartInvtory Then
      GoTo BEFORE_EXIT
   End If
   
   i = grdData.row
   mCArray.data(i, CONST_PART_ID) = Trim$(mPartID)
   mCArray.data(i, CONST_PART_CODE) = Trim$(txtPartCode.Text)
   mCArray.data(i, CONST_PART_NAME) = Trim$(txtPartName.Text)
   mCArray.data(i, CONST_QUANTITY) = Format_Number(Trim$(txtQuantity.Text), 0)
   mCArray.data(i, CONST_UNIT_SHORT_NAME) = Trim$(txtUnit.Text)
   mCArray.data(i, CONST_FILL_IN) = Trim$(txtFillIn.Text)
   mCArray.data(i, CONST_MAKE_ID) = Trim$(mMakeID)
   mCArray.data(i, CONST_MAKE_CODE) = Trim$(txtMakeCode.Text)
   mCArray.data(i, CONST_MAKE_NAME) = Trim$(txtMakeName.Text)
   mCArray.data(i, CONST_PART_TYPE_CODE) = Trim$(txtPartTypeCode.Text)
   mCArray.data(i, CONST_PART_TYPE_NAME) = Trim$(txtPartTypeName.Text)
   
   mCGridEx.Rebind
   
   grdData.row = i

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการซากอะไหล่ "), vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Remove (grdData.row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearSubData
   Else
      For i = 1 To mCArray.ItemCount
         mCArray.data(i, CONST_SEQUENCE) = i
      Next i
   End If
   
   mCGridEx.Rebind
   
   mSubMode = Ready
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim pData(CONST_1_COL_COUNT) As String
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPartInvtory Then
      GoTo BEFORE_EXIT
   End If
   
   mFlagProcessBySystem = True
   
   pData(CONST_SEQUENCE) = mCArray.ItemCount + 1
   pData(CONST_PART_ID) = Trim$(mPartID)
   pData(CONST_PART_CODE) = Trim$(txtPartCode.Text)
   pData(CONST_PART_NAME) = Trim$(txtPartName.Text)
   pData(CONST_QUANTITY) = Format_Number(Trim$(txtQuantity.Text), 0)
   pData(CONST_UNIT_SHORT_NAME) = Trim$(txtUnit.Text)
   pData(CONST_FILL_IN) = Trim$(txtFillIn.Text)
   pData(CONST_MAKE_ID) = Trim$(mMakeID)
   pData(CONST_MAKE_CODE) = Trim$(txtMakeCode.Text)
   pData(CONST_MAKE_NAME) = Trim$(txtMakeName.Text)
   pData(CONST_PART_TYPE_CODE) = Trim$(txtPartTypeCode.Text)
   pData(CONST_PART_TYPE_NAME) = Trim$(txtPartTypeName.Text)
   
   mCArray.Add (pData)
   mCGridEx.Rebind
   
   Call ClearSubData
   mFlagProcessBySystem = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mCGridEx.Rebind
   grdData.row = mCArray.ItemCount  'Highlight Last row
   
   mSubMode = Ready
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   
   If mFlagFrom753 Then
      frmEMSS753.RefreshData
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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

   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub SmartTab1_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
        Case 0
            fra1.Visible = True
            fra2.Visible = False
        Case 1
            fra1.Visible = False
            fra2.Visible = True
    End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   Err.Raise gErrhandler.LastErrNo, "SmartTab1_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   If mMainMode <> Ready And mMainMode <> Initial Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData("txtDocNo")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or (mMainMode <> Initial And mMainMode <> Ready) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เอกสารเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mPartReturnID = ""
   If Not GetReturn Then
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   
   If mFlagProcessBySystem Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = ""
   txtMakeName.Text = ""
   mPartID = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtPartTypeCode.Text = ""
   txtPartTypeName.Text = ""
   txtUnit.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMakeCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetMake Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle
   
   If mFlagProcessBySystem Then
      GoTo BEFORE_EXIT
   End If
   
   mPartID = ""
   txtPartName.Text = ""
   txtPartTypeCode.Text = ""
   txtPartTypeName.Text = ""
   txtUnit.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim GetInv As clsInventory
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mMakeID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Len(Trim$(txtPartCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartCode.Enabled Then
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Not GetPart(True) Then
'      GoTo BEFORE_EXIT
'   End If

'   If Not GetInventory(GetInv, Trim$(mMakeID), Trim$(txtPartCode.Text), , True) Then GoTo BEFORE_EXIT
'
'   mPartID = GetInv.PartID
'   txtPartName.Text = GetInv.PartName
'   txtPartTypeCode.Text = GetInv.PartTypeCode
'   txtPartTypeName.Text = GetInv.PartTypeName
'   txtUnit.Text = GetInv.UnitName

   If Not GetPart(True) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_Change()
On Error GoTo ErrHandle

   If mFlagProcessBySystem Then
      GoTo BEFORE_EXIT
   End If

   txtQuantity.Text = Format_Number(txtQuantity.Text, 0, False)
   If Len(Trim$(txtQuantity.Text)) = 1 Then
      txtQuantity.SelStart = 1
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mFlagProcessBySystem = True
   
   mMakeID = mCArray.data(grdData.row, CONST_MAKE_ID)
   txtMakeCode.Text = mCArray.data(grdData.row, CONST_MAKE_CODE)
   txtMakeName.Text = mCArray.data(grdData.row, CONST_MAKE_NAME)
   txtPartTypeCode.Text = mCArray.data(grdData.row, CONST_PART_TYPE_CODE)
   txtPartTypeName.Text = mCArray.data(grdData.row, CONST_PART_TYPE_NAME)
   mPartID = mCArray.data(grdData.row, CONST_PART_ID)
   txtPartCode.Text = mCArray.data(grdData.row, CONST_PART_CODE)
   txtPartName.Text = mCArray.data(grdData.row, CONST_PART_NAME)
   txtUnit.Text = mCArray.data(grdData.row, CONST_UNIT_SHORT_NAME)
   txtQuantity.Text = mCArray.data(grdData.row, CONST_QUANTITY)
   txtFillIn.Text = mCArray.data(grdData.row, CONST_FILL_IN)
   
   mFlagProcessBySystem = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSendName_Change()
   txtSendPosition.Text = cboSendName.Text2
End Sub

Private Sub cboSendName_Click()
   txtSendPosition.Text = cboSendName.Text2
End Sub

Private Sub cboReceiveName_Change()
   txtReceivePosition.Text = cboReceiveName.Text2
End Sub

Private Sub cboReceiveName_Click()
   txtReceivePosition.Text = cboReceiveName.Text2
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
    
   SmartTab1.AddMenu ("รายการซากอะไหล่")
   SmartTab1.AddMenu ("ข้อมูลการลงนาม")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   cboSendName.Clone = gCboOfficer
   cboReceiveName.Clone = gCboOfficer
   
   cboSendName.LockLevel = cbsOffice
   cboReceiveName.LockLevel = cbsOffice
   
   If Len(mDocNo) <> 0 Then
      txtDocNo.Text = mDocNo
      If Not GetReturn Then
         GoTo BEFORE_EXIT
      End If
      mMainMode = Ready
   Else
      mMainMode = Initial
   End If
   
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTab Then
         obj.TabStop = False
      ElseIf Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
         obj.TabStop = True
      End If
   Next
   
   Index = 0
   txtDocNo.TabIndex = Index
   Index = Index + 1
   cmdDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtFromSection.TabIndex = Index
   Index = Index + 1
   txtToSection.TabIndex = Index
   Index = Index + 1
   txtRemark.TabIndex = Index
   Index = Index + 1
   grdData2.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtMakeCode.TabIndex = Index
   Index = Index + 1
   cmdMake.TabIndex = Index
   Index = Index + 1
   txtPartCode.TabIndex = Index
   Index = Index + 1
   cmdPart.TabIndex = Index
   Index = Index + 1
   txtFillIn.TabIndex = Index
   Index = Index + 1
   txtQuantity.TabIndex = Index
   Index = Index + 1
   cmdAddItem.TabIndex = Index
   Index = Index + 1
   cmdEditItem.TabIndex = Index
   Index = Index + 1
   cmdDeleteItem.TabIndex = Index
   Index = Index + 1
   cmdSaveItem.TabIndex = Index
   Index = Index + 1
   cmdCancelItem.TabIndex = Index
   Index = Index + 1
   txtSendBy.TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   cboSendName.TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   txtSendPosition.TabIndex = Index
   Index = Index + 1
   cboReceiveName.TabIndex = Index
   Index = Index + 1
   mskDate(4).TabIndex = Index
   Index = Index + 1
   cmdDate(4).TabIndex = Index
   Index = Index + 1
   txtReceivePosition.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   cmdUpdateDoc(0).TabIndex = Index
   Index = Index + 1
   cmdUpdateDoc(1).TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtDocNo.maxLength = 20
   txtFromSection.maxLength = 100
   txtToSection.maxLength = 100
   txtRemark.maxLength = 250
   
   txtMakeCode.maxLength = 5
   txtPartCode.maxLength = 20
   txtFillIn.maxLength = 50
   txtQuantity.alignment = vbRightJustify
   txtQuantity.InputStyle = eNumberHasComma
   txtQuantity.MaxValue = 999999
   
   txtSendBy.maxLength = 100
   txtSendPosition.maxLength = 100
   txtReceivePosition.maxLength = 100

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub MySeachClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS743
   
   Set frm = New frmEMSS743
   frm.show vbModal, Me
   
   If Not frm.GetConfirm Then
      Unload frm
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   mPartReturnID = frm.GetPartReturnID
   
   If Not GetReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Unload frm
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   Err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บรรจุใน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_NAME", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 17

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_1_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CGrdArray

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_REQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-04", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)

   m_TotalWidth = 7

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.Init(CONST_2_COL_COUNT)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = True
   grdData2.AllowEdit = False
   grdData2.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   'MainMode
   Select Case mMainMode
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
            
         txtDocNo.Enabled = True
         cmdUpdateDoc(0).Visible = False
         cmdUpdateDoc(1).Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         grdData2.Enabled = True
         
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         grdData2.Enabled = True
         
         Select Case mDocSTATUS
            Case CONST_STATUS_S
               cmdUpdateDoc(0).Visible = True
               cmdUpdateDoc(1).Visible = False
               cmdUpdateDoc(0).Enabled = cBoolTag(cmdUpdateDoc(0).tag)
               
            Case CONST_STATUS_C
               cmdEdit.Enabled = False
               
               cmdUpdateDoc(0).Visible = False
               cmdUpdateDoc(1).Visible = True
               cmdUpdateDoc(1).Enabled = cBoolTag(cmdUpdateDoc(1).tag)
               
            Case Else
               cmdEdit.Enabled = False
               
               cmdUpdateDoc(0).Visible = True
               cmdUpdateDoc(1).Visible = False
               cmdUpdateDoc(0).Enabled = False
               
         End Select
         
      Case Edit
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab1" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         If Not mFlagApproveMode Then
            cmdEdit.Enabled = False
            cmdUpdateDoc(0).Visible = False
            cmdUpdateDoc(1).Visible = False
            grdData2.Enabled = True
            cmdSave.Visible = True
            cmdSave.Enabled = True
            cmdCancel.Visible = True
            cmdCancel.Enabled = True
         Else
            cmdEdit.Visible = False
            cmdUpdateDoc(0).Visible = True
            cmdUpdateDoc(1).Visible = False
            cmdUpdateDoc(0).Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            SmartTab1.Selected(1) = True
            
            mskDate(1).Enabled = True
            cmdDate(1).Enabled = True
            
            cboReceiveName.Enabled = True
            txtReceivePosition.Enabled = True
            mskDate(4).Enabled = True
            cmdDate(4).Enabled = True
            
            Me.Enabled = True
            If mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
         End If
         
   End Select
   
   'SubMode
   Select Case mSubMode
      Case Initial
         grdData.Enabled = True
         
         lblMake.ForeColor = CONST_TEXT_BLACK
         lblPart.ForeColor = CONST_TEXT_BLACK
         lblQuantity.ForeColor = CONST_TEXT_BLACK
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
      Case Ready
         grdData.Enabled = True
         
         lblMake.ForeColor = CONST_TEXT_BLUE
         lblPart.ForeColor = CONST_TEXT_BLUE
         lblQuantity.ForeColor = CONST_TEXT_BLUE
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = True
         cmdDeleteItem.Visible = True
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         If mCArray.ItemCount > 0 Then
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = True
            cmdDeleteItem.Enabled = True
            
            txtMakeCode.Enabled = True
            cmdMake.Enabled = True
            txtPartCode.Enabled = True
            cmdPart.Enabled = True
            txtFillIn.Enabled = True
            txtQuantity.Enabled = True
         Else
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = False
            cmdDeleteItem.Enabled = False
            
            txtMakeCode.Enabled = False
            cmdMake.Enabled = False
            txtPartCode.Enabled = False
            cmdPart.Enabled = False
            txtFillIn.Enabled = False
            txtQuantity.Enabled = False
         End If
         
      Case Add
         grdData.Enabled = False
         
         lblMake.ForeColor = CONST_TEXT_BLUE
         lblPart.ForeColor = CONST_TEXT_BLUE
         lblQuantity.ForeColor = CONST_TEXT_BLUE
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = True
         cmdSaveItem.Enabled = True
         cmdCancelItem.Visible = True
         cmdCancelItem.Enabled = True
         
         txtMakeCode.Enabled = True
         cmdMake.Enabled = True
         txtPartCode.Enabled = True
         cmdPart.Enabled = True
         txtFillIn.Enabled = True
         txtQuantity.Enabled = True
   
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData(Optional forApprove As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   Dim clsValidateOfficer As clsValidateCboOfficer
   Set clsValidateOfficer = New clsValidateCboOfficer
   
   
   ValidateMainData = False
   
   If forApprove Then
      If Not ValidateMaskedDate(mskDate(1), "วันที่รับคืน", True) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Missing_Data, "รายการซากอะไหล่"), vbExclamation, MSG_TITLE_EXCLAMATION
      If grdData.Enabled Then
         Me.Enabled = True
        SmartTab1.Selected(0) = True
        grdData.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If forApprove Then
      If Len(Trim$(cboReceiveName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้รับ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboReceiveName.Enabled Then
            SmartTab1.Selected(1) = True
            cboReceiveName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtReceivePosition.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รับ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtReceivePosition.Enabled Then
            SmartTab1.Selected(1) = True
            txtReceivePosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateMaskedDate(mskDate(4), "วันที่ลงนามผู้รับ", True, 1) Then
         GoTo BEFORE_EXIT
      End If
      
      'Validate Combo Officer
      Call clsValidateOfficer.AddCombo(cboReceiveName)
      If Not clsValidateOfficer.Validate Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Set clsValidateOfficer = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData(Optional ByVal isEditItem As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   ValidateSubData = False
   
   If Len(Trim$(mMakeID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         SmartTab1.Selected(0) = True
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mPartID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartCode.Enabled Then
         SmartTab1.Selected(0) = True
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtQuantity.Enabled Then
         SmartTab1.Selected(0) = True
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If isEditItem And i = grdData.row Then
      
      Else
         If mCArray.data(i, CONST_PART_ID) = mPartID Then
               MsgBox GetMsg(Duplicate_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtPartCode.Enabled Then
                  txtPartCode.SetFocus
               End If
   
            GoTo BEFORE_EXIT
         End If
      End If
   Next i
   
   ValidateSubData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   Err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True, Optional ByVal smartTabIndex As Integer) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name) Then
      Me.Enabled = True
      If smartTabIndex >= 0 Then SmartTab1.Selected(smartTabIndex) = True
      If obj.Enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   Err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function

Private Sub ClearMainData(Optional ByVal exOption As String)
On Error GoTo ErrHandle

   Dim obj As control
   
   mFlagProcessBySystem = True
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> exOption Then
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   
   lblStatus.Caption = "สถานะ -"
   
   mCArray.Clear
   mCArray2.Clear
   mCGridEx.Rebind
   mCGridEx2.Rebind
   
   mFlagProcessBySystem = False
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   Err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle
   
   mFlagProcessBySystem = True
   
   mMakeID = ""
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtPartTypeCode.Text = ""
   txtPartTypeName.Text = ""
   mPartID = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtUnit.Text = ""
   txtQuantity.Text = ""
   txtFillIn.Text = ""
   
   mFlagProcessBySystem = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Function GetReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmpRecord As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   
   Dim cls As clsPipeData
   
   GetReturn = False
   
   strServiceName = "E7_GetReturn"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", RETURN_TYPE_D) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
   mPartReturnID = SASDGetValue(gSASc, lngSout, "PART_RET_ID")
   txtDocNo.Text = SASDGetValue(gSASc, lngSout, "DOC_NO")
   mskDate(0).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   
   If SASDGetValue(gSASc, lngSout, "REC_DATE") <> "" Then
      mskDate(1).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "REC_DATE"))
   End If
   
   txtFromSection.Text = SASDGetValue(gSASc, lngSout, "FROM_SECTION")
   txtToSection.Text = SASDGetValue(gSASc, lngSout, "TO_SECTION")
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "REMARK")
   txtSendBy.Text = SASDGetValue(gSASc, lngSout, "SEND_BY")
   If SASDGetValue(gSASc, lngSout, "SEND_DATE") <> "" Then
      mskDate(2).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SEND_DATE"))
   End If
   cboSendName.TextStamp (SASDGetValue(gSASc, lngSout, "SEND_NAME"))
   txtSendPosition.Text = SASDGetValue(gSASc, lngSout, "SEND_POSITION")
   If SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE") <> "" Then
      mskDate(3).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_SEND_DATE"))
   End If
   cboReceiveName.TextStamp (SASDGetValue(gSASc, lngSout, "RECEIVE_NAME"))
   txtReceivePosition.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
   If SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE") <> "" Then
      mskDate(4).Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "SIGN_RECEIVE_DATE"))
   End If
   mDocSTATUS = SASDGetValue(gSASc, lngSout, "STATUS")
   lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)
   
   txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   'Data Detail
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_1_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   If Not cls.Init(gSASc, ColumnPipe, lngRowCount, lngColCount, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(CONST_PART_ID, "PART_ID")
   Call cls.SetValue(CONST_PART_CODE, "PART_CODE")
   Call cls.SetValue(CONST_PART_NAME, "PART_NAME")
   Call cls.SetValue(CONST_QUANTITY, "QUANTITY")
   Call cls.SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
   Call cls.SetValue(CONST_FILL_IN, "FILL_IN")
   Call cls.SetValue(CONST_MAKE_ID, "MAKE_ID")
   Call cls.SetValue(CONST_MAKE_CODE, "MAKE_CODE")
   Call cls.SetValue(CONST_MAKE_NAME, "MAKE_NAME")
   Call cls.SetValue(CONST_PART_TYPE_CODE, "PART_TYPE_CODE")
   Call cls.SetValue(CONST_PART_TYPE_NAME, "PART_TYPE_NAME")
   
   mCArray.Clear
   
   For i = 0 To lngRowCount - 1
      pData(CONST_SEQUENCE) = str(i + 1)
      pData(CONST_PART_ID) = cls.GetValue(CONST_PART_ID)
      pData(CONST_PART_CODE) = cls.GetValue(CONST_PART_CODE)
      pData(CONST_PART_NAME) = cls.GetValue(CONST_PART_NAME)
      pData(CONST_QUANTITY) = Format_Number(cls.GetValue(CONST_QUANTITY), 0)
      pData(CONST_UNIT_SHORT_NAME) = cls.GetValue(CONST_UNIT_SHORT_NAME)
      pData(CONST_FILL_IN) = cls.GetValue(CONST_FILL_IN)
      pData(CONST_MAKE_ID) = cls.GetValue(CONST_MAKE_ID)
      pData(CONST_MAKE_CODE) = cls.GetValue(CONST_MAKE_CODE)
      pData(CONST_MAKE_NAME) = cls.GetValue(CONST_MAKE_NAME)
      pData(CONST_PART_TYPE_CODE) = cls.GetValue(CONST_PART_TYPE_CODE)
      pData(CONST_PART_TYPE_NAME) = cls.GetValue(CONST_PART_TYPE_NAME)

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mCGridEx.Rebind
   Set cls = Nothing
   
   'Relate Detail [E7_PART_RETURN_REQ]
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT_1"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT_1"))
   
   If lngRowCount > 0 Then
   
      ReDim pData(lngColCount - 1) As String
      Set cls = New clsPipeData
      
      If Not cls.Init(gSASc, RowPipe, lngRowCount, lngColCount, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      mCArray2.Clear
      For i = 0 To lngRowCount - 1
         Call cls.SetValue(i, "RECORD_1")
         For j = 0 To lngColCount - 1
            Select Case j
               Case CONST_PART_REQ_ID
                  pData(CONST_PART_REQ_ID) = cls.GetValue(i)
               Case CONST_F104_NO
                  pData(CONST_F104_NO) = cls.GetValue(i)
               Case CONST_F104_DATE
                  pData(CONST_F104_DATE) = UserDateToThai(cls.GetValue(i))
            End Select
         Next j
         
         If Not mCArray2.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
      
      mCGridEx2.Rebind
      Set cls = Nothing
   End If
   
   mFlagDocNoOK = True
   mTmpDocNo = Trim$(txtDocNo.Text)
   
   GetReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetReturn")
   Err.Raise gErrhandler.LastErrNo, "GetReturn", gErrhandler.LastErrMsg
End Function

Private Function UpdateReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   UpdateReturn = False
   
   strServiceName = "E7_UpdReturn"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPTION_E) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RETURN_TYPE", CONST_RETURN_TYPE_D) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_SECTION", Trim$(txtFromSection.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_SECTION", Trim$(txtToSection.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_BY", Trim$(txtSendBy.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_DATE", DateDMY2YMD(Trim$(mskDate(2).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_NAME", Trim$(cboSendName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SEND_POSITION", Trim$(txtSendPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SIGN_SEND_DATE", DateDMY2YMD(Trim$(mskDate(3).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If mskDate(4).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "SIGN_RECEIVE_DATE", DateDMY2YMD(Trim$(mskDate(4).Text))) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", mDocSTATUS) Then
      GoTo BEFORE_EXIT:
   End If
   
    If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If

   RowCount = 0
   For i = 1 To mCArray2.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_REQ_ID", mCArray2.data(i, CONST_PART_REQ_ID), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_CNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If

   RowCount = 0
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray.data(i, CONST_PART_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray.data(i, CONST_QUANTITY), 0, False), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PRICE", "0", RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_PAY_ID", "", RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PAY_QTY", "", RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "REC_TYPE", "", RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "FILL_IN", mCArray.data(i, CONST_FILL_IN), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "PART_CNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateReturn")
   Err.Raise gErrhandler.LastErrNo, "UpdateReturn", gErrhandler.LastErrMsg
End Function

Private Function ApproveReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   ApproveReturn = False
   
   strServiceName = "E7_ApproveReturn"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_RETURN_ID", mPartReturnID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE", DateDMY2YMD(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SIGN_RECEIVE_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   ApproveReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveReturn")
   Err.Raise gErrhandler.LastErrNo, "ApproveReturn", gErrhandler.LastErrMsg
End Function

Private Function GetMake() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strServiceName As String
   
   GetMake = False
   
   strServiceName = "E6_GetMake"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", Trim$(txtMakeCode.Text)) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = SASDGetValue_Array(gSASc, lngSout, "MAKE_ID", 0)
   txtMakeName.Text = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME", 0)
   
   GetMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMake")
   Err.Raise gErrhandler.LastErrNo, "GetMake", gErrhandler.LastErrMsg
End Function

Private Function GetPart(Optional ByVal PartStatusCheck As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String

   Dim i As Long
   Dim strServiceName As String

   GetPart = False

   strServiceName = "E6_GetPart"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If

   If (PartStatusCheck) Then
      If Not SASDAddVar(gSASc, lngSin, "PART_STATUS_CHECK", "Y") Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", Trim$(mMakeID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Trim$(mPartID) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_ID", Trim$(mPartID)) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", Trim$(txtPartCode.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_CODE", "11") Then 'ซาก
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If

   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If

   mPartID = SASDGetValue_Array(gSASc, lngSout, "PART_ID", 0)
   txtPartName.Text = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", 0)
   txtPartTypeCode.Text = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE", 0)
   txtPartTypeName.Text = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_NAME", 0)
   txtUnit.Text = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME", 0)
   
   GetPart = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPart")
   Err.Raise gErrhandler.LastErrNo, "GetPart", gErrhandler.LastErrMsg
End Function

Private Function GetPartInvtory() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim intCount As Integer
   Dim strStatus As String

   GetPartInvtory = False
   
   strServiceName = "E3_GetPartInvtory"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "PART_ID", mPartID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   intCount = val(gSASc.SASDGetValue(lngSout, "CNT"))
   strStatus = SASDGetValue(gSASc, lngSout, "STATUS")
   If strStatus = "N" Then
      MsgBox ("หมายเลขพัสดุ " & txtPartCode.Text & " มีสถานะเป็นยกเลิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   ElseIf intCount = 0 Then
      If MsgBox("หมายเลขพัสดุ " & txtPartCode.Text & " ยังไม่ลงทะเบียน  ต้องการลงทะเบียนพัสดุหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
      If Not InsertInventory Then GoTo BEFORE_EXIT
   End If
   
   GetPartInvtory = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPartInvtory")
   Err.Raise gErrhandler.LastErrNo, "GetPartInvtory", gErrhandler.LastErrMsg
End Function

Private Function InsertInventory() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   InsertInventory = False
   
   strServiceName = "E6_InsInventory"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID", mPartID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "LAST_JOURNAL", DateDMY2YMD(CONST_INITIAL_DATE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BAL_FORWARD", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "TOT_STOCK", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertInventory = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertInventory")
   Err.Raise gErrhandler.LastErrNo, "InsertInventory", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String)
On Error GoTo ErrHandle

   Select Case Status
      Case CONST_STATUS_O
         DecodeDocStatus = "จัดทำเอกสาร"
         
      Case CONST_STATUS_S
         DecodeDocStatus = "ส่งคลังพัสดุ"
         
      Case CONST_STATUS_C
         DecodeDocStatus = "รับแล้ว"
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
