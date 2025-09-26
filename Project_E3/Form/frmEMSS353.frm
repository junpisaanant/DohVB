VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS353 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS353.frx":0000
   ClientHeight    =   7095
   ClientLeft      =   2070
   ClientTop       =   2130
   ClientWidth     =   11670
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   11670
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancelConfirm 
      Caption         =   "Dummy2"
      Height          =   300
      Left            =   8160
      TabIndex        =   107
      Top             =   6840
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "Dummy1"
      Height          =   300
      Left            =   7890
      TabIndex        =   106
      Top             =   6720
      Visible         =   0   'False
      Width           =   800
   End
   Begin VB.CommandButton cmdSp1 
      Caption         =   "การตัดน้ำมัน"
      Height          =   300
      Left            =   5820
      TabIndex        =   53
      Top             =   6690
      Width           =   1815
   End
   Begin VB.Frame fraHeader 
      BackColor       =   &H00FFFFFF&
      Caption         =   "หน่วยบริการหล่อลื่น"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   1665
      Left            =   60
      TabIndex        =   83
      Top             =   0
      Width           =   11535
      Begin VB.Frame fraFlagForJob_O 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame11"
         Height          =   405
         Left            =   5790
         TabIndex        =   99
         Top             =   870
         Width           =   5655
         Begin VB.CommandButton cmdMachineCode 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Left            =   5310
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   30
            Width           =   300
         End
         Begin MSMask.MaskEdBox mskMachineCode 
            Height          =   300
            Left            =   3690
            TabIndex        =   12
            Top             =   30
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ขอเบิกใช้กับยานพาหนะ/ เครื่องจักรกลหมายเลขกรม"
            Height          =   255
            Left            =   -780
            TabIndex        =   100
            Top             =   53
            Width           =   4395
         End
      End
      Begin VB.OptionButton OptFlagForJob_O 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อื่นๆ"
         Height          =   300
         Left            =   5700
         TabIndex        =   10
         Top             =   600
         Width           =   1275
      End
      Begin VB.OptionButton optFlagForJob_R 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ซ่อมบำรุง"
         Height          =   300
         Left            =   5700
         TabIndex        =   9
         Top             =   360
         Width           =   1275
      End
      Begin VB.OptionButton optFlagForJob_L 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บริการหล่อลื่น"
         Height          =   300
         Left            =   5700
         TabIndex        =   8
         Top             =   120
         Width           =   1275
      End
      Begin VB.CommandButton cmdDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   11100
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   180
         Width           =   300
      End
      Begin VB.CommandButton cmdDocDate 
         Height          =   300
         Left            =   11100
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   540
         Width           =   300
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   9780
         TabIndex        =   0
         Top             =   180
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtFromOrg 
         Height          =   315
         Left            =   1350
         TabIndex        =   4
         Top             =   540
         Width           =   3915
         _ExtentX        =   6906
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
      Begin EMS.SmartTextBox txtToUser 
         Height          =   315
         Left            =   1350
         TabIndex        =   5
         Top             =   900
         Width           =   3915
         _ExtentX        =   6906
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
      Begin MSMask.MaskEdBox mskDocDate 
         Height          =   300
         Left            =   9780
         TabIndex        =   2
         Top             =   540
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtLastMeter 
         Height          =   315
         Left            =   1350
         TabIndex        =   6
         Top             =   1260
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   6
         MaxValue        =   999999999
         MaxLength       =   11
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
      Begin EMS.SmartTextBox txtCurrentMeter 
         Height          =   315
         Left            =   4140
         TabIndex        =   7
         Top             =   1260
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   6
         MaxValue        =   999999999
         MaxLength       =   11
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
      Begin VB.Frame fraFlagForJob_L 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิง พ.6-08"
         ForeColor       =   &H00FF0000&
         Height          =   615
         Left            =   7020
         TabIndex        =   96
         Top             =   120
         Width           =   2235
         Begin VB.CommandButton cmdP608 
            Caption         =   "..."
            Height          =   300
            Left            =   1860
            TabIndex        =   105
            TabStop         =   0   'False
            Top             =   240
            Width           =   300
         End
         Begin EMS.SmartTextBox txtP608 
            Height          =   315
            Left            =   60
            TabIndex        =   97
            TabStop         =   0   'False
            Top             =   240
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin VB.Frame fraFlagForJob_R 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิง พ.4-05"
         ForeColor       =   &H00FF0000&
         Height          =   615
         Left            =   7020
         TabIndex        =   94
         Top             =   120
         Width           =   2235
         Begin VB.CommandButton cmdP601 
            Caption         =   "..."
            Height          =   300
            Left            =   1860
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   240
            Width           =   300
         End
         Begin EMS.SmartTextBox txtP601 
            Height          =   315
            Left            =   60
            TabIndex        =   95
            TabStop         =   0   'False
            Top             =   240
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขไมล์ปัจจุบัน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3045
         TabIndex        =   104
         Top             =   1260
         Width           =   1050
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขไมล์ครั้งก่อน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   103
         Top             =   1260
         Width           =   1125
      End
      Begin VB.Label lblYearMonth 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   150
         TabIndex        =   98
         Top             =   240
         Width           =   3225
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   9120
         TabIndex        =   87
         Top             =   570
         Width           =   615
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1050
         TabIndex        =   86
         Top             =   900
         Width           =   255
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "จาก"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   990
         TabIndex        =   85
         Top             =   540
         Width           =   315
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   9060
         TabIndex        =   84
         Top             =   210
         Width           =   675
      End
   End
   Begin EMS_Control.SmartTab SmartTab1 
      Height          =   315
      Left            =   300
      TabIndex        =   14
      Top             =   1740
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   556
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4680
      TabIndex        =   52
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3540
      TabIndex        =   51
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   54
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   50
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   49
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   48
      Top             =   6690
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9480
      TabIndex        =   69
      TabStop         =   0   'False
      Top             =   6270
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
      Left            =   6600
      TabIndex        =   70
      TabStop         =   0   'False
      Top             =   6270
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
      Left            =   3480
      TabIndex        =   71
      TabStop         =   0   'False
      Top             =   6270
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
      Left            =   840
      TabIndex        =   72
      TabStop         =   0   'False
      Top             =   6270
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
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   55
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   68
      Top             =   6690
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   4125
      Left            =   60
      TabIndex        =   60
      Top             =   2070
      Width           =   11535
      Begin VB.Frame Frame7 
         BackColor       =   &H00E8EFE0&
         Height          =   1635
         Left            =   120
         TabIndex        =   16
         Top             =   2430
         Width           =   11295
         Begin VB.CommandButton cmdCancelRec 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   8730
            TabIndex        =   25
            Top             =   540
            Width           =   1215
         End
         Begin VB.CommandButton cmdOKRec 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   8730
            TabIndex        =   24
            Top             =   180
            Width           =   1215
         End
         Begin VB.CommandButton cmdPetrolGrdeCode 
            Caption         =   "..."
            Height          =   300
            Left            =   3030
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   210
            Width           =   300
         End
         Begin VB.CommandButton cmdAddRec 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   9990
            TabIndex        =   21
            Top             =   180
            Width           =   1215
         End
         Begin VB.CommandButton cmdEditRec 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   9990
            TabIndex        =   22
            Top             =   540
            Width           =   1215
         End
         Begin VB.CommandButton cmdDelRec 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   9990
            TabIndex        =   23
            Top             =   900
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtUnit 
            Height          =   315
            Left            =   3030
            TabIndex        =   77
            TabStop         =   0   'False
            Top             =   570
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtRequestDesc 
            Height          =   600
            Left            =   1800
            TabIndex        =   20
            Top             =   930
            Width           =   4005
            _ExtentX        =   7064
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            MultiLine       =   -1  'True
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
         Begin EMS.SmartTextBox txtPetrolQuantity 
            Height          =   315
            Left            =   1800
            TabIndex        =   19
            Top             =   570
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   8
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
         Begin EMS.SmartTextBox txtPreviousQuantity 
            Height          =   315
            Left            =   7590
            TabIndex        =   78
            TabStop         =   0   'False
            Top             =   900
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSMask.MaskEdBox mskPreviousDate 
            Height          =   300
            Left            =   7590
            TabIndex        =   88
            TabStop         =   0   'False
            Top             =   1260
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14936298
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPetrolGradeCode 
            Height          =   315
            Left            =   1800
            TabIndex        =   17
            Top             =   210
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   80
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
         Begin EMS.SmartTextBox txtPetrolGradeDesc 
            Height          =   315
            Left            =   3360
            TabIndex        =   92
            TabStop         =   0   'False
            Top             =   210
            Width           =   4965
            _ExtentX        =   8758
            _ExtentY        =   556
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสชนิดน้ำมัน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   690
            TabIndex        =   93
            Top             =   210
            Width           =   1035
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตัดน้ำมันครั้งล่าสุด"
            Height          =   255
            Index           =   1
            Left            =   5940
            TabIndex        =   89
            Top             =   1260
            Width           =   1605
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเบิกครั้งนี้"
            ForeColor       =   &H00FF0000&
            Height          =   315
            Left            =   540
            TabIndex        =   82
            Top             =   570
            Width           =   1215
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนที่เบิกครั้งล่าสุด"
            Height          =   375
            Left            =   5880
            TabIndex        =   81
            Top             =   900
            Width           =   1575
         End
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วย"
            Height          =   255
            Left            =   2580
            TabIndex        =   80
            Top             =   570
            Width           =   615
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียด"
            Height          =   375
            Left            =   540
            TabIndex        =   79
            Top             =   930
            Width           =   1215
         End
      End
      Begin GridEX20.GridEX grdRec 
         Height          =   2295
         Left            =   120
         TabIndex        =   15
         Top             =   120
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   4048
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   6
         Column(1)       =   "frmEMSS353.frx":0005
         Column(2)       =   "frmEMSS353.frx":0125
         Column(3)       =   "frmEMSS353.frx":03B1
         Column(4)       =   "frmEMSS353.frx":04C9
         Column(5)       =   "frmEMSS353.frx":0605
         Column(6)       =   "frmEMSS353.frx":0715
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS353.frx":0811
         FormatStyle(2)  =   "frmEMSS353.frx":08F1
         FormatStyle(3)  =   "frmEMSS353.frx":0A4D
         FormatStyle(4)  =   "frmEMSS353.frx":0AFD
         FormatStyle(5)  =   "frmEMSS353.frx":0BB1
         FormatStyle(6)  =   "frmEMSS353.frx":0C89
         ImageCount      =   0
         PrinterProperties=   "frmEMSS353.frx":0D41
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   4125
      Left            =   60
      TabIndex        =   61
      Top             =   2070
      Visible         =   0   'False
      Width           =   11535
      Begin VB.Frame Frame6 
         BackColor       =   &H00E8EFE0&
         Caption         =   "จ่ายเมื่อ"
         ForeColor       =   &H00FF0000&
         Height          =   1575
         Left            =   3960
         TabIndex        =   38
         Top             =   2100
         Width           =   3375
         Begin VB.CommandButton cmdPayDate 
            Height          =   300
            Left            =   2010
            Style           =   1  'Graphical
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   450
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskPayDate 
            Height          =   300
            Left            =   720
            TabIndex        =   56
            Top             =   450
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboPayName 
            Height          =   315
            Left            =   690
            TabIndex        =   58
            Top             =   810
            Width           =   2610
            _ExtentX        =   4604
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
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "คลังพัสดุ"
            Height          =   195
            Left            =   60
            TabIndex        =   67
            Top             =   840
            Width           =   585
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ลงบัญชีพัสดุเมื่อ"
         Height          =   1575
         Left            =   7710
         TabIndex        =   39
         Top             =   270
         Width           =   3375
         Begin VB.CommandButton cmdAccountDate 
            Height          =   300
            Left            =   1680
            Style           =   1  'Graphical
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   450
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskAccountDate 
            Height          =   300
            Left            =   390
            TabIndex        =   40
            Top             =   450
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboAccountName 
            Height          =   315
            Left            =   360
            TabIndex        =   42
            Top             =   840
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "บัญชีพัสดุ"
            Height          =   315
            Left            =   2130
            TabIndex        =   66
            Top             =   -240
            Width           =   735
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รับของเมื่อ"
         ForeColor       =   &H00FF0000&
         Height          =   1575
         Left            =   7710
         TabIndex        =   43
         Top             =   2100
         Width           =   3375
         Begin VB.CommandButton cmdRecieveDate 
            Height          =   300
            Left            =   2010
            Style           =   1  'Graphical
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   300
            Width           =   315
         End
         Begin EMS.SmartTextBox txtRecievePosition 
            Height          =   315
            Left            =   720
            TabIndex        =   47
            Top             =   1020
            Width           =   1575
            _ExtentX        =   2778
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
         Begin MSMask.MaskEdBox mskRecieveDate 
            Height          =   300
            Left            =   720
            TabIndex        =   44
            Top             =   300
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboReceiveName 
            Height          =   315
            Left            =   720
            TabIndex        =   46
            Top             =   630
            Width           =   2610
            _ExtentX        =   4604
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
         Begin VB.Label lblDate25 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   75
            TabIndex        =   65
            Top             =   1080
            Width           =   600
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้รับของ"
            Height          =   195
            Left            =   120
            TabIndex        =   64
            Top             =   720
            Width           =   555
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Caption         =   "จ่ายได้"
         Height          =   1575
         Left            =   3960
         TabIndex        =   34
         Top             =   270
         Width           =   3375
         Begin VB.CommandButton cmdApprovePayDate 
            Height          =   300
            Left            =   2130
            Style           =   1  'Graphical
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   1050
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskApprovePayDate 
            Height          =   300
            Left            =   840
            TabIndex        =   36
            Top             =   1050
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboApprPayName 
            Height          =   315
            Left            =   360
            TabIndex        =   35
            Top             =   390
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   255
            Index           =   3
            Left            =   180
            TabIndex        =   91
            Top             =   1050
            Width           =   615
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าพัสดุ"
            Height          =   195
            Left            =   1065
            TabIndex        =   59
            Top             =   750
            Width           =   825
         End
      End
      Begin VB.Frame Frame10 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้อนุมัติให้เบิก"
         Height          =   1575
         Left            =   240
         TabIndex        =   29
         Top             =   2100
         Width           =   3375
         Begin VB.CommandButton cmdApproveReqDate 
            Height          =   300
            Left            =   2370
            Style           =   1  'Graphical
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   1050
            Width           =   315
         End
         Begin EMS.SmartTextBox txtApproveReqPosition 
            Height          =   315
            Left            =   1080
            TabIndex        =   31
            Top             =   690
            Width           =   1575
            _ExtentX        =   2778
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
         Begin MSMask.MaskEdBox mskApproveReqDate 
            Height          =   300
            Left            =   1080
            TabIndex        =   32
            Top             =   1050
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboApprReqName 
            Height          =   315
            Left            =   360
            TabIndex        =   30
            Top             =   300
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   255
            Index           =   2
            Left            =   420
            TabIndex        =   90
            Top             =   1050
            Width           =   615
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   315
            Left            =   360
            TabIndex        =   63
            Top             =   690
            Width           =   615
         End
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้เบิก"
         Height          =   1575
         Left            =   240
         TabIndex        =   26
         Top             =   270
         Width           =   3375
         Begin EMS.SmartTextBox txtRequestPosition 
            Height          =   315
            Left            =   1080
            TabIndex        =   28
            Top             =   810
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.ComboSelect cboRequestName 
            Height          =   315
            Left            =   360
            TabIndex        =   27
            Top             =   390
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   360
            TabIndex        =   62
            Top             =   810
            Width           =   600
         End
      End
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "สถานะ - "
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   9390
      TabIndex        =   102
      Top             =   1740
      Width           =   1035
   End
   Begin VB.Label lblStatusCut 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ตัดน้ำมัน"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   10425
      TabIndex        =   101
      Top             =   1740
      Width           =   1005
   End
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   255
      Left            =   240
      TabIndex        =   76
      Top             =   6270
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   375
      Left            =   2640
      TabIndex        =   75
      Top             =   6270
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   375
      Left            =   8400
      TabIndex        =   74
      Top             =   6270
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   375
      Left            =   5760
      TabIndex        =   73
      Top             =   6270
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS353"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'--- History ----------------------------
' Version 0.0.30 (08/06/2547)
'        1. cmdAdd_Click (Moccatong)
'              - Set mMode2 = Initial
'
' Version 0.0.41 (25/06/2547)
'        1. ตัดน้ำมันแล้วให้ถอยได้
'              - GetPetrolRequest
'                    - (Change) lblStatusCut = CStrCutStatus(mDocStatus, strConfirmCut)
'                    - (Add) cmdSp1.Caption = strConfirmCut
'              - SetModeStatusCut
'                    - (Remove) cmdSp1.Enabled = False
'                    - (Add) cmdSp1.Caption = ...
'              - cmdSp1_Click
'                    - (Remove) CheckEditDoc
'----------------------------------------

Option Explicit

Private Const CONST_FLAG_FOR_JOB_LUBRICATE = "L"  'Flag บริการหล่อลื่น
Private Const CONST_FLAG_FOR_JOB_REPAIR = "R"  'Flag ซ่อมบำรุง
Private Const CONST_FLAG_FOR_JOB_OTHER = "O" 'Flag อื่นๆ
Private Const CONST_FLAG_FOR_JOB_LUBRICATE_NAME = "บริการหล่อลื่น"
Private Const CONST_FLAG_FOR_JOB_REPAIR_NAME = "ซ่อมบำรุง"
Private Const CONST_FLAG_FOR_JOB_OTHER_NAME = "อื่นๆ"

Private Const CONST_COL_COUNT = 9

Private Const CONST_PETROL_GRADE_CODE = 0
Private Const CONST_PETROL_GRADE_DESC = 1
Private Const CONST_UNIT_SHORT_NAME = 2
Private Const CONST_PETROL_QUANTITY = 3
Private Const CONST_REQUEST_DESC = 4
Private Const CONST_PREVIOUS_QUANTITY = 5
Private Const CONST_PREVIOUS_DATE = 6

Private Const CONST_PETROL_REQ_D_ID = 7
Private Const CONST_PETROL_GRADE_ID = 8

Private Const CONST_DOC_STATUS_CLOSE = "ปิด"
Private Const CONST_DOC_STATUS_OPEN = "ยังไม่ปิด"
Private Const CONST_DOC_STATUS_NULL = ""

Private Const CONST_DOC_STATUS_CUT = "ตัดน้ำมันแล้ว"
Private Const CONST_DOC_STATUS_UNCUT = "ยังไม่ตัดน้ำมัน"

Private Const CONST_CONFIRM_CUT = "ยืนยันการตัดน้ำมัน"
Private Const CONST_CANCEL_CUT = "ยกเลิกการตัดน้ำมัน"

Private mCGridEx As CGridEX
Private mCArray As CGrdArray

Private mMode As Enum_ScrMode
Private mMode2 As Enum_ScrMode

Private mPetrolRequestId As String
Private mPetrolControlID As String
Private mServiceType As String
Private mYearMonth As String
Private mDocNO As String
Private mDohIdCar As String 'P
Private mDocSTATUS As String
Private mDocStatusP As String
Private mNotClose_RR_DocNo As String
Private mDocStatus_P405 As String

Private mDohID As String
Private mServiceTableID As String
Private mRepairOrderId As String
Private mAlreadyLoad As Boolean
Private mSetFocusTxtDocNo As Boolean
Private mHeaderCaption As String
Private mFromControl As Boolean '(จากหน้า EMSS351)
Private mPetrolGradeID As String
Private mScreenOption As String
Private mServiceOption As String

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS353"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ใบสั่งจ่ายน้ำมัน"

Public Property Let ServiceType(pServiceType As String)
   mServiceType = pServiceType
End Property

Private Sub cmdAccountDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskAccountDate)
   If mskAccountDate.Enabled Then
      mskAccountDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccountDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddRec_Click()
On Error GoTo ErrHandle

   'If Not ValidatePetrolGrade2 Then
   '   GoTo BEFORE_EXIT
   'End If

   'mMode = Edit
   mMode2 = Add

   'Call SetLocalMode
   Call SetLocalMode2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprovePayDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskApprovePayDate)
   If mskApprovePayDate.Enabled Then
      mskApprovePayDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprovePayDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApproveReqDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskApproveReqDate)
   If mskApproveReqDate.Enabled Then
      mskApproveReqDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdApproveReqDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'mMode = Edit
   If mCArray.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   'Call SetLocalMode
   Call SetLocalMode2
   
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelRec_Click")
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

   If Not CheckEditDoc("ลบใบสั่งจ่าย") Then
      GoTo BEFORE_EXIT
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm), vbDefaultButton2 + vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeletePetrolRequest Then
      GoTo BEFORE_EXIT
   End If
   
' --- 08/06/2547 ---
   mDocSTATUS = ""
   mDocStatusP = ""
   mNotClose_RR_DocNo = ""
'-------------------
   mDocNO = ""
   txtDocNo.Text = ""
   mMode = Initial
   mMode2 = Initial
   Call SetLocalMode2
   Call SetLocalMode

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

Private Sub cmdDelRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, "การจ่ายน้ำมัน"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_EXCLAMATION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   Call RemovePetrolRequestDetail
   Call FillData
   
   If mCArray.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode2
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDocDate)
   If mskDocDate.Enabled Then
      mskDocDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectPetrolRequest Then
      GoTo BEFORE_EXIT
   End If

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

Private Sub cmdEditRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateRec Then
      GoTo BEFORE_EXIT
   End If
   
   Call EditPetrolGradeReQuest
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub EditPetrolGradeReQuest()
On Error GoTo ErrHandle

   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PETROL_GRADE_ID) = mPetrolGradeID
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PETROL_GRADE_CODE) = Trim$(txtPetrolGradeCode.Text)
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PETROL_GRADE_DESC) = txtPetrolGradeDesc.Text
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_UNIT_SHORT_NAME) = txtUnit.Text
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PETROL_QUANTITY) = Format_Number(txtPetrolQuantity.Text, 1, True)
   mCArray.data(grdRec.RowIndex(grdRec.row), CONST_REQUEST_DESC) = Trim$(txtRequestDesc.Text)
   If mskPreviousDate.Text = gConstMskDate Then
      mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PREVIOUS_DATE) = ""
   Else
      mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PREVIOUS_DATE) = mskPreviousDate.Text
   End If
   
   grdRec.RefreshRowIndex (grdRec.RowIndex(grdRec.row))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditPetrolGradeReQuest")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineCode_Click()
On Error GoTo ErrHandle

   Call SelectDOH
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectDOH()
On Error GoTo ErrHandle

   Dim strNo As String
   
   frmEMSS_301.OwnerOrg = True
   frmEMSS_301.show vbModal
   
      If frmEMSS_301.gConfirm Then
         mskMachineCode.Text = frmEMSS_301.gDOH_NO
         mDohID = frmEMSS_301.gDOH_ID
         
         If Not GetRepairReqEquip Then
            Me.Enabled = True
            If mskMachineCode.Enabled Then
               mskMachineCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      End If
      
   Unload frmEMSS_301
   
   Me.Enabled = True
   If mskMachineCode.Enabled Then
      mskMachineCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Sub

Private Sub cmdNO_Click()
On Error GoTo ErrHandle

   Call SelectPetrolRequest

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectPetrolRequest() As Boolean
On Error GoTo ErrHandle

   Dim strDocNo As String
   Dim blnSelect As Boolean

   SelectPetrolRequest = False
   frmEMSS353s.PetrolControlID = mPetrolControlID
   frmEMSS353s.ServiceType = mServiceType
   frmEMSS353s.show vbModal
            
      blnSelect = frmEMSS353s.Selected
      strDocNo = frmEMSS353s.DocNo
      
   Unload frmEMSS353s
   
   If blnSelect Then
   
      mDocNO = strDocNo
      txtDocNo.Text = strDocNo
      
      mServiceOption = "1"
      If Not GetPetrolRequest Then
         mMode2 = Initial
         mMode = Initial
         Call SetLocalMode2
         Call SetLocalMode
         GoTo BEFORE_EXIT
      End If
      
      mMode = Ready
      If mCArray.ItemCount > 0 Then
         mMode2 = Ready
      Else
         mMode2 = Initial
      End If
      Call SetLocalMode2
      Call SetLocalMode
      Call SetModeStatusCut
   
   End If
   
   SelectPetrolRequest = True

BEFORE_EXIT:
   Me.Enabled = True
   If txtDocNo.Enabled Then
      txtDocNo.SetFocus
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolRequest")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolRequest", gErrhandler.LastErrMsg
End Function

Private Sub cmdOKRec_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mMode2 <> Add Then
      GoTo BEFORE_EXIT
   End If

   If Not ValidateRec Then
      GoTo BEFORE_EXIT
   End If

   Call AddPetrolRequestDetail
   
   mMode2 = Add
   Call SetLocalMode2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOKRec_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddPetrolRequestDetail()
On Error GoTo ErrHandle

   Dim pData() As String

   ReDim pData(CONST_COL_COUNT - 1) As String
 
   pData(CONST_PETROL_GRADE_CODE) = Trim$(txtPetrolGradeCode.Text)
   pData(CONST_PETROL_GRADE_DESC) = txtPetrolGradeDesc.Text
   pData(CONST_UNIT_SHORT_NAME) = txtUnit.Text
   pData(CONST_PETROL_QUANTITY) = Format_Number(txtPetrolQuantity.Text, 1, True)
   pData(CONST_REQUEST_DESC) = Trim$(txtRequestDesc.Text)
   pData(CONST_PREVIOUS_QUANTITY) = Format_PetrolQuantity(txtPreviousQuantity.Text)
   pData(CONST_PETROL_GRADE_ID) = mPetrolGradeID
   If mskPreviousDate.Text = gConstMskDate Then
       pData(CONST_PREVIOUS_DATE) = ""
   Else
       pData(CONST_PREVIOUS_DATE) = mskPreviousDate.Text
   End If

   If Not mCArray.Add(pData) Then
      GoTo BEFORE_EXIT
   End If
   
   mCGridEx.Rebind
   grdRec.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddPetrolRequestDetail")
   err.Raise gErrhandler.LastErrNo, "AddPetrolRequestDetail", gErrhandler.LastErrMsg
End Sub

Private Sub RemovePetrolRequestDetail()
On Error GoTo ErrHandle

   Dim lngRow As Long

   If grdRec.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   lngRow = grdRec.RowIndex(grdRec.row)
   mCArray.Remove lngRow
   mCGridEx.Rebind
   grdRec.row = lngRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemovePetrolRequestDetail")
   err.Raise gErrhandler.LastErrNo, "RemovePetrolRequestDetail", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   Dim strDate As String

   txtPetrolGradeCode.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PETROL_GRADE_CODE)
   txtPetrolGradeDesc.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PETROL_GRADE_DESC)
   txtUnit.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_UNIT_SHORT_NAME)
   txtPreviousQuantity.Text = Format_PetrolQuantity(mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PREVIOUS_QUANTITY))
   strDate = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PREVIOUS_DATE)
   If Len(strDate) > 0 Then
      mskPreviousDate.Text = strDate
   Else
      mskPreviousDate.Text = gConstMskDate
   End If
   
   txtPetrolQuantity.Text = Format_PetrolQuantity(mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PETROL_QUANTITY))
   txtRequestDesc.Text = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_REQUEST_DESC)
   mPetrolGradeID = mCArray.data(grdRec.RowIndex(grdRec.row), CONST_PETROL_GRADE_ID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdP601_Click() 'cmdP601 is cmdP405
On Error GoTo ErrHandle

   'Call SelectRepair
   Call SelectP405
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdP601_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectP405()
On Error GoTo ErrHandle
   
   frmEMSS422s.show vbModal
   If frmEMSS422s.Event_Select Then
      mDocStatus_P405 = frmEMSS422s.docStatus
      If mDocStatus_P405 = gReqStatus.Close Then
         MsgBox "ไม่สามารถอ้างอิงใบสั่งซ่อมที่ปิดแล้ว", vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         txtP601.Text = frmEMSS422s.REPAIR_ORDER_DOC_NO 'txtP601.Text is txtP405.Text
         mRepairOrderId = frmEMSS422s.REPAIR_ORDER_ID
         mskMachineCode.Text = frmEMSS422s.DOH_NO
         mDohID = frmEMSS422s.DOH_ID
      End If
   Else
      'mRepairOrderId = ""
   End If

BEFORE_EXIT:
   Unload frmEMSS422s
   Exit Sub
ErrHandle:
   Unload frmEMSS422s
   Call gErrhandler.LogError(MODULE_NAME, "SelectP405")
   err.Raise gErrhandler.LastErrNo, "SelectP405", gErrhandler.LastErrMsg
End Sub

Private Sub SelectRepair()
On Error GoTo ErrHandle
   
   frmEMSS421s.Doc_Status = ""
   frmEMSS421s.show vbModal
   If frmEMSS421s.gConfirm Then
      mRepairOrderId = frmEMSS421s.REPAIR_REQ_ID
      txtP601.Text = frmEMSS421s.DOC_NO
      mskMachineCode.Text = frmEMSS421s.DOH_NO
      mDohID = frmEMSS421s.DOH_ID
   Else
      'mRepairOrderId = ""
   End If
   Unload frmEMSS421s
   
   Me.Enabled = True
   If txtP601.Enabled Then
      txtP601.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectRepair")
   err.Raise gErrhandler.LastErrNo, "SelectRepair", gErrhandler.LastErrMsg
End Sub

Private Sub cmdP608_Click()
On Error GoTo ErrHandle

   Call SelectServiceTable
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdP608_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectServiceTable()
On Error GoTo ErrHandle

   Dim strID As String
   Dim strServiceOrderDetailID As String
   Dim strDocNo As String
   Dim strDohNo As String
   Dim strDohId As String
   Dim blnSelect As Boolean
   Dim strDocStatus As String
   Dim frm As frmEMSS332s
   
   Set frm = New frmEMSS332s
   
   frm.show vbModal
      blnSelect = frm.gSelect
      strID = frm.ServiceTableID
      strDocNo = frm.DocNo
      strServiceOrderDetailID = frm.ServiceTalbleDetailID
      strDohNo = frm.DohNo
      strDohId = frm.DohID
      strDocStatus = frm.docStatus
      
   Unload frm
   
   If Not blnSelect Then
      GoTo BEFORE_EXIT
   End If
   
   If strDocStatus = "ปิดแล้ว" Then
      txtP608.Text = ""
      MsgBox "ไม่สามารถยืนยันการตัดน้ำมันได้ เนื่องจากตารางบำรุงรักษาและบริการหล่อลื่นปิดแล้ว", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   mServiceTableID = strID
   mskMachineCode.Text = strDohNo
   mDohID = strDohId
   txtP608.Text = strDocNo

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectServiceTable")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPayDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskPayDate)
   If mskPayDate.Enabled Then
      mskPayDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPayDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPetrolGrdeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  Call SelectPetrolGrade

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolGrdeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim strDesc As String
   Dim blnSelect As String
   Dim strUnit As String

   SelectPetrolGrade = False

   frmEMSS_307.show vbModal
      blnSelect = frmEMSS_307.Selected
      strCode = frmEMSS_307.PetrolGradeCode
      strDesc = frmEMSS_307.PetrolGradeDesc
      strID = frmEMSS_307.PetrolGradeID
      strUnit = frmEMSS_307.UnitShortName
   Unload frmEMSS_307
   
   If blnSelect Then
   
      txtPetrolGradeCode.Text = strCode
      mPetrolGradeID = strID
      txtPetrolGradeDesc.Text = strDesc
      txtUnit.Text = strUnit
            
'      If Not ValidatePetrolGrade2 Then
'         GoTo BEFORE_EXIT
'      End If
'
'      If Not GetPetrolGrade2 Then
'         GoTo BEFORE_EXIT
'      End If
      
   End If
   
   SelectPetrolGrade = True

BEFORE_EXIT:
   
   Me.Enabled = True
   If txtPetrolGradeCode.Enabled Then
      txtPetrolGradeCode.SetFocus
   End If

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF305
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
    
   Call clsReport.AddParam(Trim$(txtDocNo.Text), "DOC_NO")
   Call clsReport.AddParam(Trim$(gUser.ORG_ID), "ORG_ID")
   Call clsReport.AddParam(Trim$(gCurrBudgetEquipType), "BUDGET_EQUIP_TYPE")
         
   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Errcode As Long

   If Not PrintReport(Errcode) Then GoTo BEFORE_EXIT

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

Private Sub cmdRecieveDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskRecieveDate)
   If mskRecieveDate.Enabled Then
      mskRecieveDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRecieveDate_Click")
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

   If Not SelectPetrolRequest Then
      GoTo BEFORE_EXIT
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

Private Sub cmdServiceUnit_Click()
On Error GoTo ErrHandle

   frmEMSS353a.show vbModal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdServiceUnit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CheckEditDoc(pAction As String) As Boolean
On Error GoTo ErrHandle

   CheckEditDoc = False

   If mDocSTATUS = gReqStatus.Close Then
      MsgBox "ไม่สามารถ" & pAction & "ได้ เนื่องจากใบสั่งจ่ายน้ำมันนี้ ถูกตัดน้ำมันไปแล้ว", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   CheckEditDoc = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDocClose")
   err.Raise gErrhandler.LastErrNo, "CheckDocClose", gErrhandler.LastErrMsg
End Function

Private Sub cmdSp1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim strComfirmCut As String
   
   'If Not CheckEditDoc("ตัดน้ำมัน") Then
   '   GoTo BEFORE_EXIT
   'End If

   Call CStrCutStatus(mDocSTATUS, strComfirmCut)

   If MsgBox(strComfirmCut, vbDefaultButton2 + vbQuestion + vbYesNo) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If mDocSTATUS = gReqStatus.Close Then
      If Not UndoUpdPetrolRequest2 Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not UpdatePetrolRequest2 Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   mServiceOption = "1"
   If Not GetPetrolRequest Then
      mMode2 = Initial
      mMode = Initial
      Call SetLocalMode2
      Call SetLocalMode
      GoTo BEFORE_EXIT
   End If
   
   Call SetModeStatusCut

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSp1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdatePetrolRequest2() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strDate As String
   Dim strFlagForJob As String
   Dim i As Long
   Dim strData As String

   UpdatePetrolRequest2 = False
   
   strServiceName = "E3_UpdPetrolRequest2"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQUEST_ID", mPetrolRequestId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDocDate.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePetrolRequest2 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolRequest2")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrolRequest2", gErrhandler.LastErrMsg
End Function

Private Function UndoUpdPetrolRequest2() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strDate As String
   Dim strFlagForJob As String
   Dim i As Long
   Dim strData As String

   UndoUpdPetrolRequest2 = False
   
   strServiceName = "E3_UndoUpdPetrolRequest2"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDocDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQUEST_ID", mPetrolRequestId) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UndoUpdPetrolRequest2 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UndoUpdPetrolRequest2")
   err.Raise gErrhandler.LastErrNo, "UndoUpdPetrolRequest2", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   
   If mSetFocusTxtDocNo Then
      mSetFocusTxtDocNo = False
      txtDocNo.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If mDocStatusP = gReqStatus.Close Then
      MsgBox "ไม่สามารถเพิ่มใบสั่งจ่ายน้ำมันได้ เนื่องจากใบรับ-จ่ายน้ำมันปิดไปแล้ว", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   'If Len(mNotClose_RR_DocNo) > 0 Then
   '   MsgBox "ไม่สามารถเพิ่มใบสั่งจ่ายน้ำมันได้ เนื่องจากมีใบสั่งจ่ายที่ยังไม่ตัดน้ำมัน", vbExclamation, MSG_TITLE_EXCLAMATION
   '   GoTo BEFORE_EXIT
   'End If

   mMode = Add
   mMode2 = Initial '08/06/2547
   Call SetLocalMode
   Call SetLocalMode2
   
   mServiceOption = "2"
   Call GetPetrolRequest


BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If mMode = Add Then
      mDocNO = ""
      txtDocNo.Text = ""
      mMode = Initial
      mMode2 = Initial
   Else
      txtDocNo.Text = mDocNO
      mServiceOption = "1"
      If Not GetPetrolRequest Then
         mMode = Initial
         mMode2 = Initial
      Else
         mMode = Ready
         If mCArray.ItemCount > 0 Then
            mMode2 = Ready
         Else
            mMode2 = Initial
         End If
      End If
   End If

   Call SetLocalMode2
   Call SetLocalMode
   Call SetModeStatusCut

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

   If Not CheckEditDoc("แก้ไขใบสั่งจ่าย") Then
      GoTo BEFORE_EXIT
   End If

   mMode = Edit
   Call SetLocalMode
   Call SetLocalMode2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If mFromControl Then
      Call frmEMSS351.ListPetrolStock
      Call FillData
   Else
'      Call frmEMSS352.GetPetrol("2")
'      Call frmEMSS352.ListPetrolTransPay
'      Call frmEMSS352.RefreshMode
      Call frmEMSS352.RefreshGrid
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not VAlidateData Then
      GoTo BEFORE_EXIT
   End If

   If mMode = Add Then
      If Not InsertPetrolRequest Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mMode = Edit Then
      If Not UpdatePetrolRequest Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   mServiceOption = "1"
   If Not GetPetrolRequest Then
      mMode2 = Initial
      mMode = Initial
      Call SetLocalMode2
      Call SetLocalMode
      GoTo BEFORE_EXIT
   End If
   
   mMode = Ready
   If mCArray.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode2
   Call SetLocalMode
   Call SetModeStatusCut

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdConfirm.tag = "CONFIRM"
   cmdCancelConfirm.tag = "CANCEL_CONFIRM"
   
   Call InitForm_Style(Me)
   Call SETUI
   Call InitGrid
    
   cboRequestName.Clone = gCboOfficer
   cboApprReqName.Clone = gCboOfficer
   cboApprPayName.Clone = gCboOfficer
   cboPayName.Clone = gCboOfficer
   cboAccountName.Clone = gCboOfficer
   cboReceiveName.Clone = gCboOfficer
   
   cboRequestName.LockLevel = cbsOffice
   cboApprReqName.LockLevel = cbsOffice
   cboApprPayName.LockLevel = cbsOffice
   cboPayName.LockLevel = cbsOffice
   cboAccountName.LockLevel = cbsOffice
   cboReceiveName.LockLevel = cbsOffice
    
   mMode = Initial
   mMode2 = Initial
   Call SetLocalMode2
   Call SetLocalMode
   
   lblYearMonth.Caption = "ประจำเดือน " & YearMonth(mYearMonth, False)
   
   fraHeader.Caption = mHeaderCaption
   lblStatusCut.Caption = ""
   
   If mCArray.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   
   If Len(mDocNO) > 0 Then
      txtDocNo.Text = mDocNO
      mServiceOption = "1"
      If Not GetPetrolRequest Then
         mMode2 = Initial
         mMode = Initial
         Call SetLocalMode2
         Call SetLocalMode
         GoTo BEFORE_EXIT
      End If
      mMode = Ready
      mMode2 = Ready
   Else
      mMode = Add
      mSetFocusTxtDocNo = True
      mServiceOption = "2"
      If Not GetPetrolRequest Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call SetLocalMode
   Call SetLocalMode2
   Call SetModeStatusCut
   
BEFORE_EXIT:
   mAlreadyLoad = True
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

   Call SmartTab1.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSS353 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdRec, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนน้ำมัน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่เบิกครั้งล่าสุด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตัดน้ำมันครั้งล่าสุด", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PETROL_REQ_D_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PETROL_GRADE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
 
   m_TotalWidth = 21

   Call CrateGrid(grdRec, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdRec, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdRec.AllowEdit = False
   grdRec.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SETUI()
On Error GoTo ErrHandle

   Frame2.Top = Frame1.Top
   Frame2.Left = Frame1.Left
   
   optFlagForJob_L = True
    
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mskMachineCode.Mask = gConstMachineMask8
   Else
      mskMachineCode.Mask = gConstMachineMask9
   End If
    
   cmdDocDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdAccountDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdApprovePayDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdApproveReqDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdRecieveDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdPayDate.Picture = LoadResPicture("CALENDAR", 0)
    
   SmartTab1.AddMenu ("รายการสั่งจ่ายน้ำมัน")
   SmartTab1.AddMenu ("ข้อมูลการลงนาม")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub grdRec_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdRec_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskAccountDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskAccountDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskAccountDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskApprovePayDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskApprovePayDate)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskApprovePayDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskApproveReqDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskApproveReqDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskApproveReqDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineCode_Change()
On Error GoTo ErrHandle

   mDohID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If mskMachineCode.Text = gConstMachineFormat8 Or mskMachineCode.Text = gConstMachineFormat9 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskMachine(mskMachineCode, True, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If mskMachineCode.Enabled Then
         mskMachineCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetRepairReqEquip Then
      Me.Enabled = True
      If mskMachineCode.Enabled Then
         mskMachineCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   If mskMachineCode.Enabled Then
      Call SetHighLightMaskEdBox(mskMachineCode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskPayDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskPayDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskPayDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRecieveDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskRecieveDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRecieveDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optFlagForJob_L_Click()
On Error GoTo ErrHandle
   
   fraFlagForJob_L.Visible = True
   fraFlagForJob_R.Visible = False
   fraFlagForJob_O.Visible = True
   mskMachineCode.Enabled = False
   cmdMachineCode.Enabled = False
   
   mRepairOrderId = ""
   txtP601.Text = ""
   Label16.ForeColor = CONST_TEXT_BLACK
   Call ClearMsk_DOH_Code(mskMachineCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optFlagForJob_L_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptFlagForJob_O_Click()
On Error GoTo ErrHandle

   fraFlagForJob_L.Visible = False
   fraFlagForJob_R.Visible = False
   fraFlagForJob_O.Visible = True
   mskMachineCode.Enabled = True
   cmdMachineCode.Enabled = True
   
   mServiceTableID = ""
   mRepairOrderId = ""
   txtP601.Text = ""
   txtP608.Text = ""
   Label16.ForeColor = CONST_TEXT_BLUE
   
   Call ClearMsk_DOH_Code(mskMachineCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptFlagForJob_O_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optFlagForJob_R_Click()
On Error GoTo ErrHandle

   fraFlagForJob_L.Visible = False
   fraFlagForJob_R.Visible = True
   fraFlagForJob_O.Visible = True
   mskMachineCode.Enabled = False
   cmdMachineCode.Enabled = False
   
   mServiceTableID = ""
   txtP608.Text = ""
   Label16.ForeColor = CONST_TEXT_BLACK
   Call ClearMsk_DOH_Code(mskMachineCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optFlagForJob_R_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
If index = 0 Then
    Frame1.Visible = True
    Frame2.Visible = False
ElseIf index = 1 Then
    Frame2.Visible = True
    Frame1.Visible = False
End If
End Sub

Private Function GetPetrolRequest() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   
   Dim strYearMonth As String
   Dim strFlagForJob As String
   Dim strDate As String
   Dim strDohNoCar As String
   Dim strConfirmCut As String

   GetPetrolRequest = False
   
   strServiceName = "E3_GetPetrolRequest"
   
   mCArray.Clear
   mCGridEx.Rebind
   grdRec.ColumnAutoResize = True
         
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
        
   If mServiceOption = "1" Then
      If Not SASDShow_Return_Get(gSASc, lngSout, , , , "เลขที่ใบสั่งจ่ายน้ำมัน") Then
         GoTo BEFORE_EXIT
      End If
      
      mDocNO = Trim$(txtDocNo.Text)
      mPetrolRequestId = SASDGetValue(gSASc, lngSout, "PETROL_REQUEST_ID")
      mPetrolControlID = SASDGetValue(gSASc, lngSout, "PETROL_CONTROL_ID")
   
      mYearMonth = SASDGetValue(gSASc, lngSout, "P_YEAR_MONTH")
      strYearMonth = YearMonth(mYearMonth, False)
      lblYearMonth.Caption = "ประจำเดือน " & strYearMonth
      
      mServiceType = SASDGetValue(gSASc, lngSout, "P_SERVICE_TYPE")
      mDohIdCar = SASDGetValue(gSASc, lngSout, "P_DOH_ID_CAR")
      strDohNoCar = SASDGetValue(gSASc, lngSout, "P_DOH_NO_CAR")
      If Len(strDohNoCar) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask8)
      ElseIf Len(strDohNoCar) = gBudgetEquipType.NonGov_DOH_NO_Lenght Then
         strDohNoCar = FormatMask(strDohNoCar, gConstMachineMask9)
      End If
      
      fraHeader.Caption = GetServiceTypeDesc2(mServiceType)
      If mServiceType = SEVICE_TYPE_CAR_FLAG Then
         fraHeader.Caption = fraHeader.Caption & " " & strDohNoCar
      End If
      mDocStatusP = SASDGetValue(gSASc, lngSout, "P_DOC_STATUS")
      fraHeader.Caption = fraHeader.Caption & " (" & CStrDocStatus(mDocStatusP) & ")"
      
      strDate = SASDGetValue(gSASc, lngSout, "DOC_DATE")
      If Len(strDate) > 0 Then
         mskDocDate.Text = UserDateToThai(strDate)
      Else
         mskDocDate.Text = gConstMskDate
      End If
      
      'SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   
      txtFromOrg.Text = SASDGetValue(gSASc, lngSout, "FROM_ORG")
      txtToUser.Text = SASDGetValue(gSASc, lngSout, "TO_USER")
      txtLastMeter.Text = Format_Number(SASDGetValue(gSASc, lngSout, "LAST_METER"), 0, True)
      txtCurrentMeter.Text = Format_Number(SASDGetValue(gSASc, lngSout, "CURRENT_METER"), 0, True)
      
   '---------------------------------------------------------------
   'Be Careful optFlagForJob_L_Click, strFlagForJob_L_Click, OptFlagForJob_O_Click
      strFlagForJob = SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB")
      If strFlagForJob = CONST_FLAG_FOR_JOB_LUBRICATE Then
         optFlagForJob_L.value = True
      ElseIf strFlagForJob = CONST_FLAG_FOR_JOB_REPAIR Then
         optFlagForJob_R.value = True
      Else
         OptFlagForJob_O.value = True
      End If
   '---------------------------------------------------------------
      mskMachineCode.Text = Format_Machine(SASDGetValue(gSASc, lngSout, "DOH_NO"), True)
      mDohID = SASDGetValue(gSASc, lngSout, "DOH_ID")
      
      mServiceTableID = SASDGetValue(gSASc, lngSout, "SERVICE_TABLE_ID")
      mRepairOrderId = SASDGetValue(gSASc, lngSout, "REPAIR_ORDER_ID")
      txtP608.Text = SASDGetValue(gSASc, lngSout, "P608")
      txtP601.Text = SASDGetValue(gSASc, lngSout, "P405")
   '---------------------------------------------------------------
   
      cboRequestName.Text = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
      txtRequestPosition.Text = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
      
      cboApprReqName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_NAME")
      txtApproveReqPosition.Text = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_POSITION")
      strDate = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_DATE")
      If Len(strDate) > 0 Then
         mskApproveReqDate.Text = UserDateToThai(strDate)
      Else
         mskApproveReqDate.Text = gConstMskDate
      End If
      
      cboApprReqName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_NAME")
      txtApproveReqPosition.Text = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_POSITION")
      cboApprPayName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_PAY_NAME")
      strDate = SASDGetValue(gSASc, lngSout, "APPROVE_PAY_DATE")
      If Len(strDate) > 0 Then
         mskApprovePayDate.Text = UserDateToThai(strDate)
      Else
         mskApprovePayDate.Text = gConstMskDate
      End If
   
      cboPayName.Text = SASDGetValue(gSASc, lngSout, "PAY_NAME")
      strDate = SASDGetValue(gSASc, lngSout, "PAY_DATE")
      If Len(strDate) > 0 Then
         mskPayDate.Text = UserDateToThai(strDate)
      Else
         mskPayDate.Text = gConstMskDate
      End If
   
      cboAccountName.Text = SASDGetValue(gSASc, lngSout, "ACCOUNT_NAME")
      strDate = SASDGetValue(gSASc, lngSout, "ACCOUNT_DATE")
      If Len(strDate) > 0 Then
         mskAccountDate.Text = UserDateToThai(strDate)
      Else
         mskAccountDate.Text = gConstMskDate
      End If
    
      cboReceiveName.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_NAME")
      txtRecievePosition.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
      strDate = SASDGetValue(gSASc, lngSout, "RECEIVE_DATE")
      If Len(strDate) > 0 Then
         mskRecieveDate.Text = UserDateToThai(strDate)
      Else
         mskRecieveDate.Text = gConstMskDate
      End If
   
      mDocSTATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
      lblStatusCut = CStrCutStatus(mDocSTATUS, strConfirmCut)
      cmdSp1.Caption = strConfirmCut
      mNotClose_RR_DocNo = SASDGetValue(gSASc, lngSout, "NOTCLOSE_RR_DOC_NO")
      
      txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
      txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
      txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
      txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
      ReDim pData(CONST_COL_COUNT) As String
   
   '***********************************************************************************
   
      lngRecordCount = val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT"))
      For i = 1 To lngRecordCount
         
         lngRow = i - 1
   
         pData(CONST_PETROL_REQ_D_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_REQ_D_ID", lngRow)
         pData(CONST_PETROL_GRADE_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_ID", lngRow)
         pData(CONST_PETROL_GRADE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_CODE", lngRow)
         pData(CONST_PETROL_GRADE_DESC) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_DESC", lngRow)
         pData(CONST_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME", lngRow)
         pData(CONST_PETROL_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "PETROL_QUANTITY", lngRow), 1, True)
         pData(CONST_REQUEST_DESC) = SASDGetValue_Array(gSASc, lngSout, "REQUEST_DESC", lngRow)
         pData(CONST_PREVIOUS_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "PREVIOUS_QUANTITY", lngRow))
         pData(CONST_PREVIOUS_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "PREVIOUS_DATE", lngRow))
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
         
      Next i
      
      mCGridEx.Rebind
      grdRec.ColumnAutoResize = True
      
   ElseIf mServiceOption = "2" Then
      If Not SASDShow_Return_Get(gSASc, lngSout, , , False) Then
         GoTo BEFORE_EXIT
      End If
      
      cboRequestName.Text = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
      cboApprReqName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_REQ_NAME")
      cboApprPayName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_PAY_NAME")
      cboPayName.Text = SASDGetValue(gSASc, lngSout, "PAY_NAME")
      cboAccountName.Text = SASDGetValue(gSASc, lngSout, "ACCOUNT_NAME")
      cboReceiveName.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_NAME")
      
   End If
   
   

   GetPetrolRequest = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolRequest")
   err.Raise gErrhandler.LastErrNo, "GetPetrolRequest", gErrhandler.LastErrMsg
End Function

Private Function CStrCutStatus(pStatus As String, ByRef pConfirmCut As String) As String
On Error GoTo ErrHandle

   Dim strResult As String
   
   CStrCutStatus = ""
   
   If pStatus = gReqStatus.Close Then
      strResult = CONST_DOC_STATUS_CUT
      pConfirmCut = CONST_CANCEL_CUT
   Else
      strResult = CONST_DOC_STATUS_UNCUT
      pConfirmCut = CONST_CONFIRM_CUT
   End If
   
   CStrCutStatus = strResult

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CStrCutStatus")
   err.Raise gErrhandler.LastErrNo, "CStrCutStatus", gErrhandler.LastErrMsg
End Function

Private Function CStrDocStatus(pStatus As String) As String
On Error GoTo ErrHandle
   
   Dim strResult As String
   
   CStrDocStatus = ""
   
   If pStatus = gReqStatus.Close Then
      strResult = CONST_DOC_STATUS_CLOSE
   ElseIf pStatus = gReqStatus.Open Then
      strResult = CONST_DOC_STATUS_OPEN
   Else
      strResult = CONST_DOC_STATUS_NULL
   End If
   
   CStrDocStatus = strResult
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CStrDocStatus")
   err.Raise gErrhandler.LastErrNo, "CStrDocStatus", gErrhandler.LastErrMsg
End Function

Private Function InsertPetrolRequest() As Boolean
On Error GoTo ErrHandle

   InsertPetrolRequest = False
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim lngRow As Long
   Dim strData As String
   
   Dim strFlagForJob As String
   Dim strDate As String

   InsertPetrolRequest = False
   
   strServiceName = "E3_InsPetrolRequest"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDocDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDocDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_ORG", txtFromOrg.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_USER", txtToUser.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "LAST_METER", Format_Number(Trim$(txtLastMeter.Text), 0, False)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CURRENT_METER", Format_Number(Trim$(txtCurrentMeter.Text), 0, False)) Then
      GoTo BEFORE_EXIT
   End If
   If mskMachineCode.Text = gConstMachineFormat8 Or mskMachineCode.Text = gConstMachineFormat9 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_ID", "") Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If optFlagForJob_L.value Then
      strFlagForJob = CONST_FLAG_FOR_JOB_LUBRICATE
   ElseIf optFlagForJob_R.value Then
      strFlagForJob = CONST_FLAG_FOR_JOB_REPAIR
   ElseIf OptFlagForJob_O.value Then
      strFlagForJob = CONST_FLAG_FOR_JOB_OTHER
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", strFlagForJob) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", mServiceTableID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_ID", mRepairOrderId) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_NAME", Trim$(cboRequestName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_POSITION", Trim$(txtRequestPosition.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_NAME", Trim$(cboApprReqName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_POSITION", Trim$(txtApproveReqPosition.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskApproveReqDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskApproveReqDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_NAME", Trim$(cboApprPayName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskApprovePayDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskApprovePayDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PAY_NAME", Trim$(cboPayName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskPayDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskPayDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_NAME", Trim$(cboAccountName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskAccountDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskAccountDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtRecievePosition.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskRecieveDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskRecieveDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", mCArray.ItemCount) Then
      GoTo BEFORE_EXIT
   End If
   
'-----------------------------------------------------------------------------------------
   
   For i = 1 To mCArray.ItemCount
      
      strData = mCArray.data(grdRec.RowIndex(i), CONST_PETROL_GRADE_ID)
      If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_GRADE_ID", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      
      strData = Format_Number(mCArray.data(grdRec.RowIndex(i), CONST_PETROL_QUANTITY), 1, False)
      If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_QUANTITY", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      
      'strData = mCArray.data(grdRec.RowIndex(i), CONST_PREVIOUS_DATE)
      'If Len(strData) = 0 Or strData = gConstMskDate Then
      '   strData = ""
      'Else
      '   strData = DateDMY2YMD(strData)
      'End If
      
      'If Not SASDAddVar_Array(gSASc, lngSin, "PREVIOUS_DATE", strData, i - 1) Then
      '   GoTo BEFORE_EXIT
      'End If
      
      'strData = mCArray.data(grdRec.RowIndex(i), CONST_PREVIOUS_QUANTITY)
      'If Not SASDAddVar_Array(gSASc, lngSin, "PREVIOUS_QUANTITY", strData, i - 1) Then
      '   GoTo BEFORE_EXIT
      'End If
      
      strData = mCArray.data(grdRec.RowIndex(i), CONST_REQUEST_DESC)
      If Not SASDAddVar_Array(gSASc, lngSin, "REQUEST_DESC", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If

   Next i

'-----------------------------------------------------------------------------------------
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertPetrolRequest = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolRequest")
   err.Raise gErrhandler.LastErrNo, "InsertPetrolRequest", gErrhandler.LastErrMsg
End Function

Private Function UpdatePetrolRequest() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strDate As String
   Dim strFlagForJob As String
   Dim i As Long
   Dim strData As String

   UpdatePetrolRequest = False
   
   strServiceName = "E3_UpdPetrolRequest"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQUEST_ID", mPetrolRequestId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDocDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDocDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FROM_ORG", txtFromOrg.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_USER", txtToUser.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "LAST_METER", Format_Number(Trim$(txtLastMeter.Text), 0, False)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CURRENT_METER", Format_Number(Trim$(txtCurrentMeter.Text), 0, False)) Then
      GoTo BEFORE_EXIT
   End If
   If mskMachineCode.Text = gConstMachineFormat8 Or mskMachineCode.Text = gConstMachineFormat9 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_ID", "") Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If optFlagForJob_L.value Then
      strFlagForJob = CONST_FLAG_FOR_JOB_LUBRICATE
   ElseIf optFlagForJob_R.value Then
      strFlagForJob = CONST_FLAG_FOR_JOB_REPAIR
   ElseIf OptFlagForJob_O.value Then
      strFlagForJob = CONST_FLAG_FOR_JOB_OTHER
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", strFlagForJob) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", mServiceTableID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_ID", mRepairOrderId) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_NAME", Trim$(cboRequestName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_POSITION", Trim$(txtRequestPosition.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_NAME", Trim$(cboApprReqName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_POSITION", Trim$(txtApproveReqPosition.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskApproveReqDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskApproveReqDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_REQ_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_NAME", Trim$(cboApprPayName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskApprovePayDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskApprovePayDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_PAY_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PAY_NAME", Trim$(cboPayName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskPayDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskPayDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_NAME", Trim$(cboAccountName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskAccountDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskAccountDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "ACCOUNT_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtRecievePosition.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskRecieveDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskRecieveDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", mCArray.ItemCount) Then
      GoTo BEFORE_EXIT
   End If

'-----------------------------------------------------------------------------------------
   
   For i = 1 To mCArray.ItemCount
      
      strData = mCArray.data(grdRec.RowIndex(i), CONST_PETROL_GRADE_ID)
      If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_GRADE_ID", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      
      strData = Format_Number(mCArray.data(grdRec.RowIndex(i), CONST_PETROL_QUANTITY), 1, False)
      If Not SASDAddVar_Array(gSASc, lngSin, "PETROL_QUANTITY", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      
      'strData = mCArray.data(grdRec.RowIndex(i), CONST_PREVIOUS_DATE)
      'If Len(strData) = 0 Or strData = gConstMskDate Then
      '   strData = ""
      'Else
      '   strData = DateDMY2YMD(strData)
      'End If
      
      'If Not SASDAddVar_Array(gSASc, lngSin, "PREVIOUS_DATE", strData, i - 1) Then
      '   GoTo BEFORE_EXIT
      'End If
      
      'strData = mCArray.data(grdRec.RowIndex(i), CONST_PREVIOUS_QUANTITY)
      'If Not SASDAddVar_Array(gSASc, lngSin, "PREVIOUS_QUANTITY", strData, i - 1) Then
      '   GoTo BEFORE_EXIT
      'End If
      
      strData = mCArray.data(grdRec.RowIndex(i), CONST_REQUEST_DESC)
      If Not SASDAddVar_Array(gSASc, lngSin, "REQUEST_DESC", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If

   Next i

'-----------------------------------------------------------------------------------------

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePetrolRequest = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolRequest")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrolRequest", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrolRequest() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   
   DeletePetrolRequest = False
   
   strServiceName = "E3_DelPetrolRequest"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_REQUEST_ID", mPetrolRequestId) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolRequest = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolRequest")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolRequest", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   Call SetMode(Me, mMode)

   If mMode = Add Then
            
      cmdDocNo.Enabled = False
      mskDocDate.Enabled = True
      cmdDocDate.Enabled = True
      
      txtFromOrg.Locked = False
      txtToUser.Locked = False
      
'      If mCArray.ItemCount > 0 Then
'         optFlagForJob_L.Enabled = False
'         optFlagForJob_R.Enabled = False
'         OptFlagForJob_O.Enabled = False
'         cmdP601.Enabled = False
'         cmdP608.Enabled = False
'         mskMachineCode.Enabled = False
'         cmdMachineCode.Enabled = False
'      Else

      optFlagForJob_L.Enabled = True
      optFlagForJob_R.Enabled = True
      OptFlagForJob_O.Enabled = True
      
      cmdP601.Enabled = True
      cmdP608.Enabled = True
      If OptFlagForJob_O Then
         mskMachineCode.Enabled = True
         cmdMachineCode.Enabled = True
      End If
'      End If
      
      cmdSp1.Visible = False
      
      cboRequestName.Enabled = True
      cboRequestName.Locked = False
      txtRequestPosition.Locked = False
      cboApprReqName.Enabled = True
      cboApprReqName.Locked = False
      txtApproveReqPosition.Locked = False
      mskApproveReqDate.Enabled = True
      cmdApproveReqDate.Enabled = True
      cboApprPayName.Enabled = True
      cboApprPayName.Locked = False
      mskApprovePayDate.Enabled = True
      cmdApprovePayDate.Enabled = True
      mskPayDate.Enabled = True
      cmdPayDate.Enabled = True
      cboPayName.Enabled = True
      cboPayName.Locked = False
      mskAccountDate.Enabled = True
      cmdAccountDate.Enabled = True
      cboAccountName.Enabled = True
      cboAccountName.Locked = False
      mskRecieveDate.Enabled = True
      cmdRecieveDate.Enabled = True
      cboReceiveName.Enabled = True
      cboReceiveName.Locked = False
      txtRecievePosition.Locked = False
      
      txtDocNo.Text = ""
      Call ClearText
      optFlagForJob_L = True
      
      txtCreater.Text = ""
      txtCreateDate.Text = ""
      txtUpdater.Text = ""
      txtUpdateDate.Text = ""
      
      If mAlreadyLoad Then 'แก้ Form_Load ที่ mMode = Add จะ err
         Me.Enabled = True
         txtDocNo.SetFocus
      End If
      
   ElseIf mMode = Edit Then
   
      cmdDocNo.Enabled = False
      mskDocDate.Enabled = True
      cmdDocDate.Enabled = True
      
      txtFromOrg.Locked = False
      txtToUser.Locked = False
      
      If mCArray.ItemCount > 0 Then
         optFlagForJob_L.Enabled = False
         optFlagForJob_R.Enabled = False
         OptFlagForJob_O.Enabled = False
         cmdP601.Enabled = False
         cmdP608.Enabled = False
         mskMachineCode.Enabled = False
         cmdMachineCode.Enabled = False
      Else
         optFlagForJob_L.Enabled = True
         optFlagForJob_R.Enabled = True
         OptFlagForJob_O.Enabled = True
         
         cmdP601.Enabled = True
         cmdP608.Enabled = True
         If OptFlagForJob_O Then
            mskMachineCode.Enabled = True
            cmdMachineCode.Enabled = True
         End If
      End If
      
      cmdSp1.Visible = False
      
      cboRequestName.Enabled = True
      cboRequestName.Locked = False
      txtRequestPosition.Locked = False
      cboApprReqName.Enabled = True
      cboApprReqName.Locked = False
      txtApproveReqPosition.Locked = False
      mskApproveReqDate.Enabled = True
      cmdApproveReqDate.Enabled = True
      cboApprPayName.Enabled = True
      cboApprPayName.Locked = False
      mskApprovePayDate.Enabled = True
      cmdApprovePayDate.Enabled = True
      mskPayDate.Enabled = True
      cmdPayDate.Enabled = True
      cboPayName.Enabled = True
      cboPayName.Locked = False
      mskAccountDate.Enabled = True
      cmdAccountDate.Enabled = True
      cboAccountName.Enabled = True
      cboAccountName.Locked = False
      mskRecieveDate.Enabled = True
      cmdRecieveDate.Enabled = True
      cboReceiveName.Enabled = True
      cboReceiveName.Locked = False
      txtRecievePosition.Locked = False
      
      'txtUpdater.Text = ""
      'txtUpdateDate.Text = ""
      
      Me.Enabled = True
      txtDocNo.SetFocus

   ElseIf mMode = Initial Then
   
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
   
      txtFromOrg.Locked = True
      txtToUser.Locked = True
      optFlagForJob_L.Enabled = False
      optFlagForJob_R.Enabled = False
      OptFlagForJob_O.Enabled = False
      cmdP601.Enabled = False
      cmdP608.Enabled = False
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
      mskMachineCode.Enabled = False
      cmdMachineCode.Enabled = False
      
      cmdSp1.Visible = False
      
      cboRequestName.Enabled = False
      cboRequestName.Locked = True
      txtRequestPosition.Locked = True
      cboApprReqName.Enabled = False
      cboApprReqName.Locked = True
      txtApproveReqPosition.Locked = True
      mskApproveReqDate.Enabled = False
      cmdApproveReqDate.Enabled = False
      cboApprPayName.Enabled = False
      cboApprPayName.Locked = True
      mskApprovePayDate.Enabled = False
      cmdApprovePayDate.Enabled = False
      mskPayDate.Enabled = False
      cmdPayDate.Enabled = False
      cboPayName.Enabled = False
      cboPayName.Locked = True
      mskAccountDate.Enabled = False
      cmdAccountDate.Enabled = False
      cboAccountName.Enabled = False
      cboAccountName.Locked = True
      mskRecieveDate.Enabled = False
      cmdRecieveDate.Enabled = False
      cboReceiveName.Enabled = False
      cboReceiveName.Locked = True
      txtRecievePosition.Locked = True
   
      Call ClearText
      optFlagForJob_L = True
   
   ElseIf mMode = Ready Then

      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
   
      txtFromOrg.Locked = True
      txtToUser.Locked = True
      optFlagForJob_L.Enabled = False
      optFlagForJob_R.Enabled = False
      OptFlagForJob_O.Enabled = False
      cmdP601.Enabled = False
      cmdP608.Enabled = False
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
      mskMachineCode.Enabled = False
      cmdMachineCode.Enabled = False
      
      cmdSp1.Visible = True
      
      cboRequestName.Enabled = True
      cboRequestName.Locked = True
      txtRequestPosition.Locked = True
      cboApprReqName.Enabled = True
      cboApprReqName.Locked = True
      txtApproveReqPosition.Locked = True
      mskApproveReqDate.Enabled = False
      cmdApproveReqDate.Enabled = False
      cboApprPayName.Enabled = True
      cboApprPayName.Locked = True
      mskApprovePayDate.Enabled = False
      cmdApprovePayDate.Enabled = False
      mskPayDate.Enabled = False
      cmdPayDate.Enabled = False
      cboPayName.Enabled = True
      cboPayName.Locked = True
      mskAccountDate.Enabled = False
      cmdAccountDate.Enabled = False
      cboAccountName.Enabled = True
      cboAccountName.Locked = True
      mskRecieveDate.Enabled = False
      cmdRecieveDate.Enabled = False
      cboReceiveName.Enabled = True
      cboReceiveName.Locked = True
      txtRecievePosition.Locked = True
   
   ElseIf mMode = -1 Then
   
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
   
      txtFromOrg.Locked = True
      txtToUser.Locked = True
      optFlagForJob_L.Enabled = False
      optFlagForJob_R.Enabled = False
      OptFlagForJob_O.Enabled = False
      cmdP601.Enabled = False
      cmdP608.Enabled = False
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
      mskMachineCode.Enabled = False
      cmdMachineCode.Enabled = False
      
      cmdSp1.Enabled = False
      
      cboRequestName.Enabled = False
      cboRequestName.Locked = True
      txtRequestPosition.Locked = True
      cboApprReqName.Enabled = False
      cboApprReqName.Locked = True
      txtApproveReqPosition.Locked = True
      mskApproveReqDate.Enabled = False
      cboApprPayName.Enabled = False
      cboApprPayName.Locked = True
      mskApprovePayDate.Enabled = False
      mskPayDate.Enabled = False
      cboPayName.Enabled = False
      cboPayName.Locked = True
      mskAccountDate.Enabled = False
      cboAccountName.Enabled = False
      cboAccountName.Locked = True
      mskRecieveDate.Enabled = False
      cboReceiveName.Enabled = False
      cboReceiveName.Locked = True
      txtRecievePosition.Locked = True
   
   End If
   
   If mMode2 = Add Then
      cmdSave.Visible = False
      cmdCancel.Visible = False
   End If

   cboRequestName.TabStop = Not cboRequestName.Locked
   txtRequestPosition.TabStop = Not txtRequestPosition.Locked
   cboApprReqName.TabStop = Not cboApprReqName.Locked
   txtApproveReqPosition.TabStop = Not txtApproveReqPosition.Locked
   cboApprPayName.TabStop = Not cboApprPayName.Locked
   cboPayName.TabStop = Not cboPayName.Locked
   cboAccountName.TabStop = Not cboAccountName.Locked
   cboReceiveName.TabStop = Not cboReceiveName.Locked
   txtRecievePosition.TabStop = Not txtRecievePosition.Locked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode2()
On Error GoTo ErrHandle

   If mMode2 = Add Then
       
      txtPetrolGradeCode.Locked = False
      txtPetrolQuantity.Locked = False
      txtRequestDesc.Locked = False
      
      cmdAddRec.Enabled = False
      cmdAddRec.Visible = True
      cmdEditRec.Enabled = False
      cmdEditRec.Visible = False
      cmdDelRec.Enabled = False
      cmdDelRec.Visible = False
      cmdOKRec.Visible = True
      cmdCancelRec.Visible = True
      
      grdRec.Enabled = False
      cmdPetrolGrdeCode.Enabled = True
      
      txtPetrolGradeCode.Text = ""
      txtPetrolQuantity.Text = ""
      txtRequestDesc.Text = ""
      txtPreviousQuantity.Text = ""
      mskPreviousDate.Text = gConstMskDate
      
      'cmdCancel.Enabled = False
      'cmdSave.Enabled = False
      
      cmdSp1.Enabled = False
      
      Me.Enabled = True
      If txtPetrolGradeCode.Enabled And txtPetrolGradeCode.Visible Then
         txtPetrolGradeCode.SetFocus
      End If
            
   ElseIf mMode2 = Edit Then
   
'      txtPetrolGradeCode.Locked = False
'      txtPetrolQuantity.Locked = False
'      txtRequestDesc.Locked = False
'
'      cmdAddRec.Enabled = False
'      cmdAddRec.Visible = False
'      cmdEditRec.Enabled = False
'      cmdEditRec.Visible = True
'      cmdDelRec.Enabled = False
'      cmdDelRec.Visible = False
'      cmdOKRec.Visible = True
'      cmdCancelRec.Visible = True
'
'      grdRec.Enabled = False
'      cmdPetrolGrdeCode.Enabled = True
'
'      cmdCancel.Enabled = False
'      cmdSave.Enabled = False
'
'      Me.Enabled = True
'      If txtPetrolGradeCode.Enabled And txtPetrolGradeCode.Visible Then
'         txtPetrolGradeCode.SetFocus
'      End If
      
   ElseIf mMode2 = Initial Then
   
      txtPetrolGradeCode.Locked = True
      txtPetrolQuantity.Locked = True
      txtRequestDesc.Locked = True
      
      '--------------------------------
      '21/05/2547 18:05
      'If mMode = Add Then
      '   cmdAddRec.Enabled = False
      'Else
         cmdAddRec.Enabled = True
      'End If
      '--------------------------------
      cmdAddRec.Visible = True
      cmdEditRec.Enabled = False
      cmdEditRec.Visible = False
      cmdDelRec.Enabled = False
      cmdDelRec.Visible = False
      cmdOKRec.Visible = False
      cmdCancelRec.Visible = False
      
      grdRec.Enabled = False
      cmdPetrolGrdeCode.Enabled = False
      
      txtPetrolGradeCode.Text = ""
      txtPetrolQuantity.Text = ""
      txtRequestDesc.Text = ""
      
      'cmdCancel.Enabled = True
      'cmdSave.Enabled = True
      
      cmdSp1.Enabled = False
   
   ElseIf mMode2 = Ready Then
   
      txtPetrolGradeCode.Locked = False
      txtPetrolQuantity.Locked = False
      txtRequestDesc.Locked = False
   
      cmdAddRec.Enabled = True
      cmdAddRec.Visible = True
      cmdEditRec.Enabled = True
      cmdEditRec.Visible = True
      cmdDelRec.Enabled = True
      cmdDelRec.Visible = True
      cmdOKRec.Visible = False
      cmdCancelRec.Visible = False
      
      grdRec.Enabled = True
      cmdPetrolGrdeCode.Enabled = True
      
      'cmdCancel.Enabled = True
      'cmdSave.Enabled = True
      
      If mDocSTATUS = gReqStatus.Close Then
         cmdSp1.Enabled = cBoolTag(cmdCancelConfirm.tag)
      Else
         cmdSp1.Enabled = cBoolTag(cmdConfirm.tag)
      End If
      
   End If
      
   If mMode <> Add And mMode <> Edit Then
   
      txtPetrolGradeCode.Locked = True
      txtPetrolQuantity.Locked = True
      txtRequestDesc.Locked = True
      
      cmdAddRec.Enabled = False
      cmdEditRec.Enabled = False
      cmdDelRec.Enabled = False
      
      cmdPetrolGrdeCode.Enabled = False

   Else
'         If mCArray.ItemCount > 0 Then
'            optFlagForJob_L.Enabled = False
'            optFlagForJob_R.Enabled = False
'            OptFlagForJob_O.Enabled = False
'            cmdP601.Enabled = False
'            cmdP608.Enabled = False
'            mskMachineCode.Enabled = False
'            cmdMachineCode.Enabled = False
'         Else
'            optFlagForJob_L.Enabled = True
'            optFlagForJob_R.Enabled = True
'            OptFlagForJob_O.Enabled = True
'            cmdP601.Enabled = True
'            cmdP608.Enabled = True
'            If OptFlagForJob_O Then
'               mskMachineCode.Enabled = True
'               cmdMachineCode.Enabled = True
'            End If
'         End If
   End If
   
   txtPetrolGradeCode.TabStop = Not txtPetrolGradeCode.Locked
   txtPetrolQuantity.TabStop = Not txtPetrolQuantity.Locked
   txtRequestDesc.TabStop = Not txtRequestDesc.Locked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode2")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode2", gErrhandler.LastErrMsg
End Sub

Private Sub ClearText()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   grdRec.ColumnAutoResize = True

   lblStatusCut.Caption = ""

   txtFromOrg.Text = ""
   txtToUser.Text = ""
   
   txtLastMeter.Text = ""
   txtCurrentMeter.Text = ""
   
   txtP601.Text = ""
   txtP608.Text = ""
   
   mskDocDate.Text = gConstMskDate
   
   Call ClearMsk_DOH_Code(mskMachineCode)

   cboRequestName.Text = ""
   txtRequestPosition.Text = ""
   
   cboApprReqName.Text = ""
   txtApproveReqPosition.Text = ""
   mskApproveReqDate.Text = gConstMskDate
   
   cboApprPayName.Text = ""
   mskApprovePayDate.Text = gConstMskDate
   
   mskPayDate.Text = gConstMskDate
   cboPayName.Text = ""
   
   mskAccountDate.Text = gConstMskDate
   cboAccountName.Text = ""

   mskRecieveDate.Text = gConstMskDate
   cboReceiveName.Text = ""
   txtRecievePosition.Text = ""
   
   txtCreateDate.Text = ""
   txtCreater.Text = ""
   txtUpdateDate.Text = ""
   txtUpdater.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearText")
   err.Raise gErrhandler.LastErrNo, "ClearText", gErrhandler.LastErrMsg
End Sub

Private Sub txtApproveReqPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtApproveReqPosition)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtApproveReqPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   If mMode = Ready Then
      mPetrolRequestId = ""
      mMode = Initial
      Call SetLocalMode
      Call SetLocalMode2
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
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

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If

   If Not (mMode = Initial Or mMode = Ready) Then
      GoTo BEFORE_EXIT
   End If

   txtDocNo.Text = Trim$(txtDocNo.Text)
   If Len(txtDocNo.Text) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdDocNo.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   mServiceOption = "1"
   If Not GetPetrolRequest Then
      mMode2 = Initial
      mMode = Initial
      Call SetLocalMode2
      Call SetLocalMode
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mMode = Ready
   If mCArray.ItemCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetLocalMode2
   Call SetLocalMode
   Call SetModeStatusCut
   
   Me.Enabled = True
   If txtDocNo.Enabled Then
      Call SetHighLightTextBox(txtDocNo)
   End If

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

Private Sub SetModeStatusCut()
On Error GoTo ErrHandle

   If mDocSTATUS = gReqStatus.Close Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdSp1.Caption = CONST_CANCEL_CUT
      cmdSp1.Enabled = cBoolTag(cmdCancelConfirm.tag)
   Else
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdSp1.Caption = CONST_CONFIRM_CUT
      cmdSp1.Enabled = cBoolTag(cmdConfirm.tag)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeStatusCut")
   err.Raise gErrhandler.LastErrNo, "SetModeStatusCut", gErrhandler.LastErrMsg
End Sub

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim lngCount As Long
   Dim cls As clsValidateCboOfficer

   VAlidateData = False
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateGetRec Then
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtFromOrg.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtFromOrg.Enabled Then
         txtFromOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtToUser.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtToUser.Enabled Then
         txtToUser.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   lngCount = mCArray.ItemCount
   If lngCount = 0 Then
      MsgBox GetMsg(Missing_Data, "ในตารางอย่างน้อย 1 รายการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      If cmdAddRec.Enabled And cmdAddRec.Visible Then
         cmdAddRec.SetFocus
      ElseIf txtPetrolGradeCode.Enabled And txtPetrolGradeCode.Visible Then
         txtPetrolGradeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'ผู้เบิก
   If Len(Trim$(cboRequestName.Text)) > 0 Or Len(Trim$(txtRequestPosition.Text)) > 0 Then
      If Len(Trim$(cboRequestName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If cboRequestName.Enabled Then
            cboRequestName.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(Trim$(txtRequestPosition.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If txtRequestPosition.Enabled Then
            txtRequestPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ผู้อนุมัติให้เบิก
   If Len(Trim$(cboApprReqName.Text)) > 0 Or Len(Trim$(txtApproveReqPosition.Text)) > 0 Then
      If Len(Trim$(cboApprReqName.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้อนุมัติให้เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If cboApprReqName.Enabled Then
            cboApprReqName.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(Trim$(txtApproveReqPosition.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติให้เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If txtApproveReqPosition.Enabled Then
            txtApproveReqPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Date(mskApproveReqDate.Text, False, , "วันที่อนุมัติให้เบิก") Then
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskApproveReqDate.Enabled Then
         mskApproveReqDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskApproveReqDate.Text <> gConstMskDate Then
      If DateCompare(mskDocDate.Text, mskApproveReqDate.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่อนุมัติให้เบิก", " วันที่อนุมัติให้เบิกต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskApproveReqDate.Enabled Then
            mskApproveReqDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'จ่ายได้ (หัวหน้าพัสดุ)
   If Not Validate_Date(mskApprovePayDate.Text, False, , "วันที่จ่ายได้") Then
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskApprovePayDate.Enabled Then
         mskApprovePayDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskApprovePayDate.Text <> gConstMskDate Then
      If DateCompare(mskDocDate.Text, mskApprovePayDate.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่จ่ายได้", " วันที่จ่ายได้ต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskApprovePayDate.Enabled Then
            mskApprovePayDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ลงบัญชีพัสดุเมื่อ
   If Not Validate_Date(mskAccountDate.Text, False, , "วันที่ลงบัญชีพัสดุ") Then
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskAccountDate.Enabled Then
         mskAccountDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskAccountDate.Text <> gConstMskDate Then
      If DateCompare(mskDocDate.Text, mskAccountDate.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ลงบัญชีพัสดุ", " วันที่ลงบัญชีพัสดุต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(1) = True
         If mskAccountDate.Enabled Then
            mskAccountDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'จ่ายเมื่อ
   If Not Validate_Date(mskPayDate.Text, True, , "วันที่จ่าย") Then
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskPayDate.Enabled Then
         mskPayDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(mskDocDate.Text, mskPayDate.Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, "วันที่จ่าย", " วันที่จ่ายต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskPayDate.Enabled Then
         mskPayDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Len(Trim$(cboPayName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "คลังพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If cboPayName.Enabled Then
         cboPayName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'รับของเมื่อ
   If Not Validate_Date(mskRecieveDate.Text, True, , "วันที่รับของ") Then
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskRecieveDate.Enabled Then
         mskRecieveDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(mskPayDate.Text, mskRecieveDate.Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, "วันที่รับของ", " วันที่รับของต้องไม่น้อยกว่าวันที่จ่าย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If mskRecieveDate.Enabled Then
         mskRecieveDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboReceiveName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ผู้รับของ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If cboReceiveName.Enabled Then
         cboReceiveName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtRecievePosition.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้รับของ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(1) = True
      If txtRecievePosition.Enabled Then
         txtRecievePosition.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
  
   
   If Not ValidateDohNull Then
      GoTo BEFORE_EXIT
   End If
   
   'Validate Officer
   Set cls = New clsValidateCboOfficer
   Call cls.AddCombo(cboRequestName)
   Call cls.AddCombo(cboApprReqName)
   Call cls.AddCombo(cboApprPayName)
   Call cls.AddCombo(cboPayName)
   Call cls.AddCombo(cboAccountName)
   Call cls.AddCombo(cboReceiveName)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   VAlidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateGetRec() As Boolean
On Error GoTo ErrHandle

   ValidateGetRec = False
   
   If Not Validate_Date_MaskEd(mskDocDate, "วันที่เอกสาร", True) Then
      Me.Enabled = True
      If mskDocDate.Enabled Then
         mskDocDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optFlagForJob_L.value Then
      If Len(Trim$(txtP608.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "อ้างอิง พ. 6-08"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cmdP601.Enabled Then
            cmdP608.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf optFlagForJob_R.value Then
      If Len(Trim$(txtP601.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "อ้างอิง พ. 4-05"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cmdP601.Enabled Then
            cmdP601.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf OptFlagForJob_O.value Then
      If Not Validate_MskMachine(mskMachineCode, True, "หมายเลขเครื่องจักรกล") Then
         Me.Enabled = True
         If mskMachineCode.Enabled Then
            mskMachineCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateGetRec = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGetRec")
   err.Raise gErrhandler.LastErrNo, "ValidateGetRec", gErrhandler.LastErrMsg
End Function

Private Function ValidateRec() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim strID As String

   ValidateRec = False

   If Len(Trim$(txtPetrolGradeCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPetrolGradeCode.Enabled Then
         txtPetrolGradeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPetrolGradeDesc.Text)) = 0 Or Len(Trim$(txtUnit.Text)) = 0 Then
      If Not GetPetrolGrade Then
         Me.Enabled = True
         If txtPetrolGradeCode.Enabled Then
            txtPetrolGradeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
'   If Len(Trim$(txtPreviousQuantity.Text)) = 0 Then
'      If Not ValidatePetrolGrade2 Then
'         GoTo BEFORE_EXIT
'      End If
'      If Not GetPetrolGrade2 Then
'         Me.Enabled = True
'         If txtPetrolGradeCode.Enabled Then
'            txtPetrolGradeCode.SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      End If
'   End If

'------------------------------------------------
'Check Dup
   strID = mPetrolGradeID
   For i = 1 To mCArray.ItemCount
      If strID = mCArray.data(grdRec.RowIndex(i), CONST_PETROL_GRADE_ID) Then
         
         If mMode2 <> Add Then
            If i <> grdRec.row Then
               MsgBox GetMsg(Duplicate_Data, "รหัสชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtPetrolGradeCode.Enabled Then
                  txtPetrolGradeCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         Else
            MsgBox GetMsg(Duplicate_Data, "รหัสชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtPetrolGradeCode.Enabled Then
               txtPetrolGradeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   
      End If
   Next i
'------------------------------------------------
   
   If Len(Trim$(txtPetrolQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนเบิกครั้งนี้"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPetrolQuantity.Enabled Then
         txtPetrolQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If CDbl(txtPetrolQuantity.Text) = 0 Then
      MsgBox GetMsg(Invalid_Data, "จำนวนเบิกครั้งนี้", " จำนวนเบิกครั้งนี้ต้องมากกว่า 0"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPetrolQuantity.Enabled Then
         txtPetrolQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   ValidateRec = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRec")
   err.Raise gErrhandler.LastErrNo, "ValidateRec", gErrhandler.LastErrMsg
End Function

Private Function ValidatePetrolGrade2() As Boolean
On Error GoTo ErrHandle

   ValidatePetrolGrade2 = False
   
   If Not Validate_Date_MaskEd(mskDocDate, "วันที่", True) Then
      Me.Enabled = True
      If mskDocDate.Enabled Then
         mskDocDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not (optFlagForJob_L.value Or optFlagForJob_R.value Or OptFlagForJob_O.value) Then
      MsgBox GetMsg(Missing_Data, ""), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      optFlagForJob_L.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(mDohID) = 0 Then
      
      If optFlagForJob_L.value Then
         MsgBox GetMsg(Missing_Data, "อ้างอิง พ. 6-08"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cmdP608.Enabled Then
            cmdP608.SetFocus
         End If
      ElseIf optFlagForJob_R.value Then
         MsgBox GetMsg(Missing_Data, "อ้างอิง พ. 6-01"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cmdP601.Enabled Then
            cmdP601.SetFocus
         End If
      ElseIf OptFlagForJob_O.value Then
      '***********************************************
      ' Validate mskMachineCode
         If Not Validate_MskMachine(mskMachineCode, False, "หมายเลขเครื่องจักรกล") Then
            Me.Enabled = True
            If mskMachineCode.Enabled Then
               mskMachineCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         If Not GetRepairReqEquip Then
            Me.Enabled = True
            If mskMachineCode.Enabled Then
               mskMachineCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
    '***********************************************
      End If
      GoTo BEFORE_EXIT
      
   End If
   
   ValidatePetrolGrade2 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidatePetrolGrade2")
   err.Raise gErrhandler.LastErrNo, "ValidatePetrolGrade2", gErrhandler.LastErrMsg
End Function

Private Sub txtMachineCode_Change()
On Error GoTo ErrHandle

   mDohID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMachineCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Let DocNo(pDocNo As String)
   mDocNO = pDocNo
End Property

Public Property Let DohIdCar(pDohIdCar As String)
   mDohIdCar = pDohIdCar
End Property

Public Property Let PetrolControlID(pPetrolControlID As String)
   mPetrolControlID = pPetrolControlID
End Property

Private Sub txtFromOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtFromOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_Change()
On Error GoTo ErrHandle

   mPetrolGradeID = ""
   txtPetrolGradeDesc.Text = ""
   txtUnit.Text = ""
   txtPreviousQuantity.Text = ""
   mskPreviousDate.Text = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPetrolGradeCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPetrolGrade Then
      Me.Enabled = True
      If txtPetrolGradeCode.Enabled Then
         txtPetrolGradeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Not ValidatePetrolGrade2 Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not GetPetrolGrade2 Then
'      Me.Enabled = True
'      If txtPetrolGradeCode.Enabled Then
'         txtPetrolGradeCode.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If

   Me.Enabled = True
   Call SetHighLightTextBox(txtPetrolGradeCode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetRepairReqEquip() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String

   GetRepairReqEquip = False
   
   strServiceName = "E4_GetRepairReqEquip"
   strServiceOption = "1"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(mskMachineCode.Text, False)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "เครื่องจักรกล") Then
      GoTo BEFORE_EXIT
   End If
 
   mDohID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   
   GetRepairReqEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetRepairReqEquip")
   err.Raise gErrhandler.LastErrNo, "GetRepairReqEquip", gErrhandler.LastErrMsg
End Function

Private Function GetPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   GetPetrolGrade = False
   
   strServiceName = "E3_GetPetrolGrade"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", Trim$(txtPetrolGradeCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "รหัสชนิดน้ำมัน") Then
      GoTo BEFORE_EXIT
   End If
 
   strStatus = gSASc.SASDGetValue(lngSout, "STATUS")
   If strStatus = "N" Then
      gDetail = "รหัสชนิดน้ำมัน " & Trim$(txtPetrolGradeCode.Text) & " ยกเลิกการใช้งาน"
      MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   mPetrolGradeID = gSASc.SASDGetValue(lngSout, "PETROL_GRADE_ID")
   txtPetrolGradeDesc.Text = gSASc.SASDGetValue(lngSout, "PETROL_GRADE_DESC")
   txtUnit.Text = gSASc.SASDGetValue(lngSout, "UNIT_SHORT_NAME")
   
   GetPetrolGrade = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "GetPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Function GetPetrolGrade2() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngModelType As Long
   Dim strDate As String

   GetPetrolGrade2 = False
   
   strServiceName = "E3_GetPetrolGrade2"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   'If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", Trim$(txtPetrolGradeCode.Text)) Then
   '   GoTo BEFORE_EXIT
   'End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", mPetrolGradeID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
      GoTo BEFORE_EXIT
   End If
   If mskDocDate.Text = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(mskDocDate.Text)
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If

   txtPreviousQuantity.Text = gSASc.SASDGetValue(lngSout, "PETROL_QUANTITY")
   strDate = gSASc.SASDGetValue(lngSout, "DOC_DATE")
   If Len(strDate) > 0 Then
      mskPreviousDate.Text = UserDateToThai(strDate)
   Else
      mskPreviousDate.Text = gConstMskDate
   End If

   GetPetrolGrade2 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPetrolGrade2")
   err.Raise gErrhandler.LastErrNo, "GetPetrolGrade2", gErrhandler.LastErrMsg
End Function

Private Sub txtPetrolQuantity_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPetrolQuantity)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolQuantity_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolQuantity_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtPetrolQuantity.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolQuantity_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRecievePosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRecievePosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecievePosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReQuestPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRequestPosition)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReQuestPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToUser_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtToUser)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToUser_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Let HeaderCaption(pStr As String)
   mHeaderCaption = pStr
End Property

Public Property Let FromControl(pBln As Boolean) '(จากหน้า EMSS351)
   mFromControl = pBln
End Property

Public Property Let LetYearMonth(pYearMonth As String)
   mYearMonth = pYearMonth
End Property

Private Function ValidateDohNull() As Boolean
On Error GoTo ErrHandle
   
   ValidateDohNull = False
   
   If OptFlagForJob_O.value Then
      
      If Len(mDohID) = 0 And Not (mskMachineCode.Text = gConstMachineFormat8 Or mskMachineCode.Text = gConstMachineFormat9) Then
         If Not GetRepairReqEquip Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      If mskMachineCode.Text = gConstMachineFormat8 Or mskMachineCode.Text = gConstMachineFormat9 Then
         If MsgBox("ต้องการบันทึกใบสั่งจ่ายน้ำมัน โดยที่ไม่ระบุหมายเลขเครื่องจักรกลหรือไม่", vbExclamation + vbYesNo, MSG_TITLE_EXCLAMATION) = vbNo Then
            Me.Enabled = True
            If mskMachineCode.Enabled Then
               mskMachineCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   
   End If
   
   ValidateDohNull = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDohNull")
   err.Raise gErrhandler.LastErrNo, "ValidateDohNull", gErrhandler.LastErrMsg
End Function

Public Property Let ScreenOption(sOption As String)
   mScreenOption = sOption
End Property

Private Sub cboRequestName_Click()
   txtRequestPosition.Text = cboRequestName.Text2
End Sub

Private Sub cboRequestName_Change()
   txtRequestPosition.Text = cboRequestName.Text2
End Sub

Private Sub cboApprReqName_Click()
   txtApproveReqPosition.Text = cboApprReqName.Text2
End Sub

Private Sub cboApprReqName_Change()
   txtApproveReqPosition.Text = cboApprReqName.Text2
End Sub

Private Sub cboReceiveName_Click()
   txtRecievePosition.Text = cboReceiveName.Text2
End Sub

Private Sub cboReceiveName_Change()
   txtRecievePosition.Text = cboReceiveName.Text2
End Sub
