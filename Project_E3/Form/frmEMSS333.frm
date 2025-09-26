VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS333 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   7245
   ClientLeft      =   465
   ClientTop       =   1020
   ClientWidth     =   12165
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7245
   ScaleWidth      =   12165
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox chkOvh 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เบิกเพื่อซ่อมปรับปรุงสภาพ"
      Height          =   255
      Left            =   5050
      TabIndex        =   6
      Top             =   360
      Width           =   2175
   End
   Begin VB.Frame Frame10 
      BackColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   7680
      TabIndex        =   145
      Top             =   330
      Width           =   3915
      Begin VB.OptionButton optSame_org_Y 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เบิกภายในศูนย์เครื่องจักรกล"
         Height          =   350
         Left            =   300
         TabIndex        =   14
         Top             =   150
         Value           =   -1  'True
         Width           =   1605
      End
      Begin VB.OptionButton optSame_org_N 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เบิกข้ามศูนย์เครื่องจักรกล"
         Height          =   350
         Left            =   2220
         TabIndex        =   15
         Top             =   150
         Width           =   1365
      End
   End
   Begin VB.CheckBox chkComponent 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เบิกเฉพาะ Component"
      Height          =   195
      Left            =   9720
      TabIndex        =   16
      Top             =   960
      Width           =   1935
   End
   Begin EMS_Control.SmartTab SmartTab1 
      Height          =   375
      Left            =   120
      TabIndex        =   22
      Top             =   930
      Width           =   5565
      _ExtentX        =   9816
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   735
      Left            =   0
      TabIndex        =   114
      Top             =   0
      Width           =   11595
      Begin VB.Frame fraCaseStock 
         BackColor       =   &H00FFFFFF&
         Height          =   705
         Left            =   2730
         TabIndex        =   144
         Top             =   -60
         Visible         =   0   'False
         Width           =   2205
         Begin VB.OptionButton OptStock_E7 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เข้าคลังพัสดุ"
            Height          =   255
            Left            =   60
            TabIndex        =   4
            Top             =   120
            Value           =   -1  'True
            Width           =   1125
         End
         Begin VB.OptionButton OptStock_Lubricate 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เข้าโรงงาน/หน่วยหล่อลื่น"
            Height          =   255
            Left            =   60
            TabIndex        =   5
            Top             =   390
            Width           =   2055
         End
      End
      Begin VB.Frame Frame13 
         BackColor       =   &H00FFFFFF&
         Height          =   435
         Left            =   0
         TabIndex        =   133
         Top             =   -60
         Width           =   2715
         Begin VB.OptionButton optFor_repair_R 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เบิกเพื่อซ่อม"
            Height          =   255
            Left            =   60
            TabIndex        =   0
            Top             =   120
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton optFor_repair_S 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เบิกเพื่อStock"
            Height          =   255
            Left            =   1290
            TabIndex        =   1
            Top             =   120
            Width           =   1395
         End
      End
      Begin VB.Frame Frame12 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   2760
         TabIndex        =   128
         Top             =   -60
         Width           =   8835
         Begin VB.CommandButton cmdDoc_date 
            Height          =   300
            Left            =   5940
            Style           =   1  'Graphical
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   60
            Width           =   300
         End
         Begin VB.CommandButton cmdDoc_no 
            Caption         =   "..."
            Height          =   300
            Left            =   8520
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   60
            Width           =   300
         End
         Begin EMS.SmartTextBox txtDoc_no 
            Height          =   315
            Left            =   7170
            TabIndex        =   12
            Top             =   60
            Width           =   1335
            _ExtentX        =   2355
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
         Begin EMS.SmartTextBox txtPeriod 
            Height          =   315
            Left            =   4110
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   60
            Width           =   345
            _ExtentX        =   609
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
         Begin MSMask.MaskEdBox mskDoc_date 
            Height          =   300
            Left            =   4830
            TabIndex        =   10
            Top             =   60
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskMachineID 
            Height          =   315
            Left            =   1620
            TabIndex        =   7
            Top             =   60
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14936298
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   3150
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   60
            Width           =   585
            _ExtentX        =   1032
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
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   2955
            TabIndex        =   143
            Top             =   60
            Width           =   105
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งวด"
            Height          =   195
            Left            =   3795
            TabIndex        =   132
            Top             =   60
            Width           =   270
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   15
            TabIndex        =   131
            Top             =   60
            Width           =   1560
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   4470
            TabIndex        =   130
            Top             =   60
            Width           =   315
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-04"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   6255
            TabIndex        =   129
            Top             =   60
            Width           =   870
         End
      End
      Begin VB.Frame Frame11 
         BackColor       =   &H00FFFFFF&
         Height          =   435
         Left            =   0
         TabIndex        =   134
         Top             =   300
         Width           =   2715
         Begin VB.OptionButton optFor_job_R 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ซ่อมบำรุง"
            Height          =   255
            Left            =   1500
            TabIndex        =   3
            Top             =   120
            Width           =   1035
         End
         Begin VB.OptionButton optFor_job_L 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บริการหล่อลื่น"
            Height          =   255
            Left            =   60
            TabIndex        =   2
            Top             =   120
            Value           =   -1  'True
            Width           =   1335
         End
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame7"
         Height          =   375
         Left            =   4950
         TabIndex        =   138
         Top             =   420
         Width           =   2685
         Begin VB.CommandButton cmdP608 
            Caption         =   "..."
            Height          =   300
            Left            =   2310
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   0
            Width           =   330
         End
         Begin EMS.SmartTextBox txtP608 
            Height          =   315
            Left            =   990
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   0
            Width           =   1305
            _ExtentX        =   2302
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
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงพ.6-08"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   45
            TabIndex        =   139
            Top             =   0
            Width           =   900
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame6"
         Height          =   375
         Left            =   2700
         TabIndex        =   135
         Top             =   420
         Visible         =   0   'False
         Width           =   4965
         Begin VB.CommandButton cmdP405 
            Caption         =   "..."
            Height          =   300
            Left            =   4620
            TabIndex        =   19
            Top             =   0
            Width           =   300
         End
         Begin EMS.SmartTextBox txtP601 
            Height          =   315
            Left            =   1020
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   0
            Width           =   1300
            _ExtentX        =   2302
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
         Begin EMS.SmartTextBox txtP405 
            Height          =   315
            Left            =   3300
            TabIndex        =   18
            Top             =   0
            Width           =   1300
            _ExtentX        =   2302
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงพ.6-01"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   60
            TabIndex        =   137
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงพ.4-05"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2355
            TabIndex        =   136
            Top             =   0
            Width           =   900
         End
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   78
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   79
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   80
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   83
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3540
      TabIndex        =   81
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4680
      TabIndex        =   82
      Top             =   6600
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9920
      TabIndex        =   88
      TabStop         =   0   'False
      Top             =   6180
      Width           =   1700
      _ExtentX        =   2990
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
      Left            =   6800
      TabIndex        =   89
      TabStop         =   0   'False
      Top             =   6180
      Width           =   1700
      _ExtentX        =   2990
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
      Left            =   3660
      TabIndex        =   90
      TabStop         =   0   'False
      Top             =   6180
      Width           =   1700
      _ExtentX        =   2990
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
      Left            =   690
      TabIndex        =   91
      TabStop         =   0   'False
      Top             =   6180
      Width           =   1700
      _ExtentX        =   2990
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
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10465
      TabIndex        =   84
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10465
      TabIndex        =   85
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame fra4 
      BackColor       =   &H00E8EFE0&
      Height          =   4815
      Left            =   0
      TabIndex        =   94
      Top             =   1290
      Visible         =   0   'False
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00E8EFE0&
         Height          =   1035
         Left            =   1200
         TabIndex        =   104
         Top             =   3600
         Width           =   9195
         Begin EMS.SmartTextBox txtReturn_quantity 
            Height          =   315
            Left            =   4740
            TabIndex        =   77
            TabStop         =   0   'False
            Top             =   600
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtReturn_part_code 
            Height          =   315
            Left            =   1500
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   240
            Width           =   2415
            _ExtentX        =   4260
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
         Begin EMS.SmartTextBox txtGet_quantity 
            Height          =   315
            Left            =   1500
            TabIndex        =   76
            TabStop         =   0   'False
            Top             =   600
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   7
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtReturn_part_name 
            Height          =   315
            Left            =   4740
            TabIndex        =   75
            TabStop         =   0   'False
            Top             =   240
            Width           =   4095
            _ExtentX        =   7223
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
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            Height          =   195
            Left            =   2580
            TabIndex        =   113
            Top             =   660
            Width           =   645
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            Height          =   195
            Left            =   4500
            TabIndex        =   112
            Top             =   300
            Width           =   195
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขอะไหล่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   111
            Top             =   300
            Width           =   1095
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนที่จ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   525
            TabIndex        =   110
            Top             =   660
            Width           =   870
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนที่คืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3870
            TabIndex        =   105
            Top             =   660
            Width           =   825
         End
      End
      Begin GridEX20.GridEX grdData4 
         Height          =   3285
         Left            =   120
         TabIndex        =   73
         Top             =   240
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   5794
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
         ColumnsCount    =   13
         Column(1)       =   "frmEMSS333.frx":0000
         Column(2)       =   "frmEMSS333.frx":0124
         Column(3)       =   "frmEMSS333.frx":0228
         Column(4)       =   "frmEMSS333.frx":0330
         Column(5)       =   "frmEMSS333.frx":0428
         Column(6)       =   "frmEMSS333.frx":0528
         Column(7)       =   "frmEMSS333.frx":0628
         Column(8)       =   "frmEMSS333.frx":0734
         Column(9)       =   "frmEMSS333.frx":0838
         Column(10)      =   "frmEMSS333.frx":094C
         Column(11)      =   "frmEMSS333.frx":0A68
         Column(12)      =   "frmEMSS333.frx":0B64
         Column(13)      =   "frmEMSS333.frx":0C68
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS333.frx":0D64
         FormatStyle(2)  =   "frmEMSS333.frx":0E44
         FormatStyle(3)  =   "frmEMSS333.frx":0FA0
         FormatStyle(4)  =   "frmEMSS333.frx":1050
         FormatStyle(5)  =   "frmEMSS333.frx":1104
         FormatStyle(6)  =   "frmEMSS333.frx":11DC
         ImageCount      =   0
         PrinterProperties=   "frmEMSS333.frx":1294
      End
   End
   Begin VB.Frame fra3 
      BackColor       =   &H00E8EFE0&
      Height          =   4815
      Left            =   0
      TabIndex        =   92
      Top             =   1290
      Width           =   11655
      Begin GridEX20.GridEX grdData3 
         Height          =   3315
         Left            =   120
         TabIndex        =   64
         Top             =   60
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   5847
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
         ColumnsCount    =   13
         Column(1)       =   "frmEMSS333.frx":146C
         Column(2)       =   "frmEMSS333.frx":1590
         Column(3)       =   "frmEMSS333.frx":1694
         Column(4)       =   "frmEMSS333.frx":179C
         Column(5)       =   "frmEMSS333.frx":1894
         Column(6)       =   "frmEMSS333.frx":1994
         Column(7)       =   "frmEMSS333.frx":1A94
         Column(8)       =   "frmEMSS333.frx":1BA0
         Column(9)       =   "frmEMSS333.frx":1CB4
         Column(10)      =   "frmEMSS333.frx":1DD0
         Column(11)      =   "frmEMSS333.frx":1ED4
         Column(12)      =   "frmEMSS333.frx":1FD0
         Column(13)      =   "frmEMSS333.frx":20A0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS333.frx":2178
         FormatStyle(2)  =   "frmEMSS333.frx":2258
         FormatStyle(3)  =   "frmEMSS333.frx":23B4
         FormatStyle(4)  =   "frmEMSS333.frx":2464
         FormatStyle(5)  =   "frmEMSS333.frx":2518
         FormatStyle(6)  =   "frmEMSS333.frx":25F0
         ImageCount      =   0
         PrinterProperties=   "frmEMSS333.frx":26A8
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Caption         =   "ยกเลิกการเบิก"
         Height          =   1215
         Left            =   120
         TabIndex        =   126
         Top             =   3540
         Width           =   11355
         Begin VB.CommandButton cmdCloseProcument 
            Caption         =   "ปิดใบเบิก"
            Height          =   360
            Left            =   9690
            TabIndex        =   70
            Top             =   -240
            Width           =   1395
         End
         Begin VB.CheckBox chkPartial_complete 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ได้รับอะไหล่ครบแล้ว"
            Enabled         =   0   'False
            Height          =   315
            Left            =   180
            TabIndex        =   65
            Top             =   0
            Width           =   3675
         End
         Begin VB.CommandButton cmdCancel3 
            Caption         =   "ยกเลิก"
            Height          =   360
            Left            =   9690
            TabIndex        =   72
            Top             =   630
            Visible         =   0   'False
            Width           =   1395
         End
         Begin VB.CheckBox chkPartial_cancel2 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ยกเลิกใบเบิก เนื่องจากมีการจ่ายผิดใบ"
            Height          =   315
            Left            =   180
            TabIndex        =   68
            Top             =   900
            Width           =   3675
         End
         Begin VB.CheckBox chkPartial_cancel1 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ยกเลิกใบเบิก เนื่องจากไม่ต้องการจัดซื้อ"
            Height          =   315
            Left            =   180
            TabIndex        =   67
            Top             =   600
            Width           =   3675
         End
         Begin VB.CheckBox chkPartial_close 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ปิดใบเบิก เนื่องจากไม่ต้องการอะไหล่ที่ค้างจ่าย"
            Height          =   315
            Left            =   180
            TabIndex        =   66
            Top             =   300
            Width           =   3675
         End
         Begin VB.CommandButton cmdSave3 
            Caption         =   "แก้ไข"
            Height          =   360
            Left            =   9690
            TabIndex        =   71
            Top             =   180
            Width           =   1395
         End
         Begin EMS.SmartTextBox txtReturn_remark 
            Height          =   840
            Left            =   4980
            TabIndex        =   69
            Top             =   180
            Width           =   4455
            _ExtentX        =   7858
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
         Begin VB.Label Label17 
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   4980
            TabIndex        =   127
            Top             =   -60
            Width           =   1515
         End
      End
   End
   Begin VB.Frame fra2 
      BackColor       =   &H00E8EFE0&
      Height          =   4815
      Left            =   0
      TabIndex        =   93
      Top             =   1290
      Visible         =   0   'False
      Width           =   11655
      Begin GridEX20.GridEX grdData2 
         Height          =   3105
         Left            =   120
         TabIndex        =   54
         Top             =   210
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   5477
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
         ColumnsCount    =   6
         Column(1)       =   "frmEMSS333.frx":2880
         Column(2)       =   "frmEMSS333.frx":29A4
         Column(3)       =   "frmEMSS333.frx":2A9C
         Column(4)       =   "frmEMSS333.frx":2B98
         Column(5)       =   "frmEMSS333.frx":2C90
         Column(6)       =   "frmEMSS333.frx":2D98
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS333.frx":2E90
         FormatStyle(2)  =   "frmEMSS333.frx":2F70
         FormatStyle(3)  =   "frmEMSS333.frx":30CC
         FormatStyle(4)  =   "frmEMSS333.frx":317C
         FormatStyle(5)  =   "frmEMSS333.frx":3230
         FormatStyle(6)  =   "frmEMSS333.frx":3308
         ImageCount      =   0
         PrinterProperties=   "frmEMSS333.frx":33C0
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Height          =   1335
         Left            =   120
         TabIndex        =   115
         Top             =   3330
         Width           =   11415
         Begin VB.CommandButton cmdAdd_desc 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   61
            Top             =   180
            Width           =   1245
         End
         Begin VB.CommandButton cmdEdit_desc 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   62
            Top             =   540
            Width           =   1245
         End
         Begin VB.CommandButton cmdDel_desc 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10020
            TabIndex        =   63
            Top             =   900
            Width           =   1245
         End
         Begin EMS.SmartTextBox txtDesc_species 
            Height          =   315
            Left            =   2700
            TabIndex        =   56
            Top             =   180
            Width           =   2475
            _ExtentX        =   4366
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtDesc_part_no 
            Height          =   315
            Left            =   1200
            TabIndex        =   59
            Top             =   540
            Width           =   2475
            _ExtentX        =   4366
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtDesc_type 
            Height          =   315
            Left            =   5640
            TabIndex        =   57
            Top             =   180
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtDesc_other 
            Height          =   315
            Left            =   1200
            TabIndex        =   60
            Top             =   900
            Width           =   8355
            _ExtentX        =   14737
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtdesc_model 
            Height          =   315
            Left            =   8400
            TabIndex        =   58
            Top             =   180
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtDesc_part_order 
            Height          =   315
            Left            =   1200
            TabIndex        =   55
            Top             =   180
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   9
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลำดับที่"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Left            =   0
            TabIndex        =   125
            Top             =   180
            Width           =   1155
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขอะไหล่"
            Height          =   375
            Left            =   60
            TabIndex        =   120
            Top             =   540
            Width           =   1095
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อื่นๆ"
            Height          =   255
            Left            =   60
            TabIndex        =   119
            Top             =   900
            Width           =   1095
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            Height          =   195
            Left            =   5295
            TabIndex        =   118
            Top             =   180
            Width           =   300
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชนิด"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Left            =   2220
            TabIndex        =   117
            Top             =   180
            Width           =   435
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รุ่น"
            Height          =   375
            Left            =   8100
            TabIndex        =   116
            Top             =   180
            Width           =   255
         End
      End
   End
   Begin VB.Frame fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   4815
      Left            =   0
      TabIndex        =   95
      Top             =   1290
      Width           =   11655
      Begin VB.CheckBox chkReceive 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รับของ"
         Height          =   255
         Left            =   7620
         TabIndex        =   48
         Top             =   3060
         Width           =   765
      End
      Begin VB.Frame fraReceive 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้รับ"
         ForeColor       =   &H00000000&
         Height          =   1335
         Left            =   8460
         TabIndex        =   146
         Top             =   3000
         Width           =   3075
         Begin VB.CommandButton cmdDate_Receive 
            Height          =   300
            Left            =   2080
            Style           =   1  'Graphical
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   960
            Width           =   300
         End
         Begin EMS.SmartTextBox txtReceivePos 
            Height          =   315
            Left            =   780
            TabIndex        =   50
            Top             =   600
            Width           =   2150
            _ExtentX        =   3784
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
         Begin MSMask.MaskEdBox mskDate_Receive 
            Height          =   300
            Left            =   780
            TabIndex        =   51
            Top             =   960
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
            Left            =   180
            TabIndex        =   49
            Top             =   240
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
         Begin VB.Label lblReceivePos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   135
            TabIndex        =   148
            Top             =   600
            Width           =   600
         End
         Begin VB.Label lblReceiveDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   147
            Top             =   960
            Width           =   315
         End
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1020
         TabIndex        =   53
         Top             =   4410
         Width           =   10515
         _ExtentX        =   18547
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin VB.CheckBox chkApprove 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อนุมัติให้เบิก"
         Height          =   255
         Left            =   3210
         TabIndex        =   43
         Top             =   3060
         Width           =   1215
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้อนุมัติให้เบิก"
         ForeColor       =   &H00FF0000&
         Height          =   1335
         Left            =   4470
         TabIndex        =   102
         Top             =   3030
         Width           =   3075
         Begin EMS.SmartTextBox txtApprove_position 
            Height          =   315
            Left            =   780
            TabIndex        =   45
            Top             =   600
            Width           =   2150
            _ExtentX        =   3784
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
         Begin MSMask.MaskEdBox mskDate_approve 
            Height          =   300
            Left            =   780
            TabIndex        =   46
            Top             =   960
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdDate_approve 
            Height          =   300
            Left            =   2080
            Style           =   1  'Graphical
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   960
            Width           =   300
         End
         Begin EMS.ComboSelect cboApproveName 
            Height          =   315
            Left            =   180
            TabIndex        =   44
            Top             =   240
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
         Begin VB.Label lblApproveDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   360
            TabIndex        =   122
            Top             =   960
            Width           =   375
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   345
            Left            =   120
            TabIndex        =   103
            Top             =   600
            Width           =   615
         End
      End
      Begin VB.Frame Frame8 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้เบิก"
         ForeColor       =   &H00FF0000&
         Height          =   1335
         Left            =   120
         TabIndex        =   100
         Top             =   3030
         Width           =   3000
         Begin VB.CommandButton cmdDate_Request 
            Height          =   300
            Left            =   2020
            Style           =   1  'Graphical
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   960
            Width           =   300
         End
         Begin EMS.SmartTextBox txtRequest_position 
            Height          =   315
            Left            =   720
            TabIndex        =   40
            Top             =   630
            Width           =   2145
            _ExtentX        =   3784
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
         Begin MSMask.MaskEdBox mskDate_Request 
            Height          =   300
            Left            =   720
            TabIndex        =   41
            Top             =   960
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboRequestName 
            Height          =   315
            Left            =   120
            TabIndex        =   39
            Top             =   240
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   300
            TabIndex        =   121
            Top             =   960
            Width           =   375
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   315
            Left            =   60
            TabIndex        =   101
            Top             =   600
            Width           =   615
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายการอะไหล่ที่ใช้"
         Height          =   2865
         Left            =   120
         TabIndex        =   96
         Top             =   150
         Width           =   11415
         Begin VB.CommandButton cmdCopy_part 
            Caption         =   "คัดลอกรายการ"
            Height          =   300
            Left            =   7710
            TabIndex        =   35
            Top             =   2100
            Width           =   1305
         End
         Begin VB.CommandButton cmdEq_system_id 
            Caption         =   "..."
            Height          =   300
            Left            =   4350
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   1770
            Width           =   300
         End
         Begin VB.CommandButton cmdMake 
            Caption         =   "..."
            Height          =   300
            Left            =   4350
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   2130
            Width           =   300
         End
         Begin VB.CommandButton cmdDel_part 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10170
            TabIndex        =   38
            Top             =   2460
            Width           =   1185
         End
         Begin VB.CommandButton cmdAdd_part 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   7710
            TabIndex        =   36
            Top             =   2460
            Width           =   1185
         End
         Begin VB.CommandButton cmdMachineBrandID 
            Caption         =   "..."
            Height          =   300
            Left            =   4350
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   2490
            Width           =   300
         End
         Begin EMS.SmartTextBox txtPart_type_name 
            Height          =   315
            Left            =   10500
            TabIndex        =   86
            TabStop         =   0   'False
            Top             =   1830
            Visible         =   0   'False
            Width           =   2955
            _ExtentX        =   5212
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
         Begin EMS.SmartTextBox txtPart_type_code 
            Height          =   315
            Left            =   8520
            TabIndex        =   87
            TabStop         =   0   'False
            Top             =   1830
            Visible         =   0   'False
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtPart_code 
            Height          =   315
            Left            =   2730
            TabIndex        =   32
            Top             =   2460
            Width           =   1590
            _ExtentX        =   2805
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   1200
            TabIndex        =   25
            Top             =   2130
            Width           =   825
            _ExtentX        =   1455
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtPart_name 
            Height          =   315
            Left            =   4680
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   2460
            Width           =   2955
            _ExtentX        =   5212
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
         Begin GridEX20.GridEX grdData1 
            Height          =   1455
            Left            =   120
            TabIndex        =   23
            Top             =   240
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   2566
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
            ColumnsCount    =   7
            Column(1)       =   "frmEMSS333.frx":3598
            Column(2)       =   "frmEMSS333.frx":36BC
            Column(3)       =   "frmEMSS333.frx":37C0
            Column(4)       =   "frmEMSS333.frx":38C8
            Column(5)       =   "frmEMSS333.frx":39C8
            Column(6)       =   "frmEMSS333.frx":3ACC
            Column(7)       =   "frmEMSS333.frx":3BCC
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS333.frx":3CD8
            FormatStyle(2)  =   "frmEMSS333.frx":3DB8
            FormatStyle(3)  =   "frmEMSS333.frx":3F14
            FormatStyle(4)  =   "frmEMSS333.frx":3FC4
            FormatStyle(5)  =   "frmEMSS333.frx":4078
            FormatStyle(6)  =   "frmEMSS333.frx":4150
            ImageCount      =   0
            PrinterProperties=   "frmEMSS333.frx":4208
         End
         Begin EMS.SmartTextBox txtPart_order 
            Height          =   315
            Left            =   1200
            TabIndex        =   24
            Top             =   1770
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   9
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtMake_code 
            Height          =   315
            Left            =   2730
            TabIndex        =   29
            Top             =   2100
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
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
         Begin EMS.SmartTextBox txtMake_name 
            Height          =   315
            Left            =   4680
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   2100
            Width           =   2955
            _ExtentX        =   5212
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
         Begin EMS.SmartTextBox txtEq_system_no 
            Height          =   315
            Left            =   2730
            TabIndex        =   26
            Top             =   1740
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999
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
         Begin EMS.SmartTextBox txtEq_system_name 
            Height          =   315
            Left            =   4680
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2955
            _ExtentX        =   5212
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
         Begin VB.CommandButton cmdEdit_part 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   8940
            TabIndex        =   37
            Top             =   2460
            Width           =   1185
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสระบบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2010
            TabIndex        =   141
            Top             =   1800
            Width           =   660
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2085
            TabIndex        =   140
            Top             =   2130
            Width           =   585
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลำดับที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   660
            TabIndex        =   124
            Top             =   1770
            Width           =   480
         End
         Begin VB.Label Label44 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนที่ขอเบิก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   99
            Top             =   2130
            Width           =   1065
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1725
            TabIndex        =   98
            Top             =   2490
            Width           =   960
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสพัสดุ"
            Height          =   195
            Left            =   7875
            TabIndex        =   97
            Top             =   1830
            Visible         =   0   'False
            Width           =   600
         End
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   255
         Left            =   120
         TabIndex        =   123
         Top             =   4410
         Width           =   735
      End
   End
   Begin VB.Label lblStatus 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "สถานะ -"
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   6270
      TabIndex        =   142
      Top             =   900
      Width           =   3375
   End
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   195
      Left            =   180
      TabIndex        =   109
      Top             =   6240
      Width           =   435
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   195
      Left            =   2880
      TabIndex        =   108
      Top             =   6240
      Width           =   645
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   195
      Left            =   8900
      TabIndex        =   107
      Top             =   6240
      Width           =   885
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   195
      Left            =   6000
      TabIndex        =   106
      Top             =   6240
      Width           =   675
   End
End
Attribute VB_Name = "frmEMSS333"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS333"
Private mLock As New clsLockUI
Private Const TITLE_NAME = " ใบเบิก-จ่ายอะไหล่"

Private Const CONST_EQ_SYSTEM_LEVEL_MAIN = "2"

Private Const CONST_SERVICE_OPTION_PARTIAL_CLOSE = "1"
Private Const CONST_SERVICE_OPTION_UNDO_PARTIAL_CLOSE = "2"
Private Const CONST_SERVICE_OPTION_CANCEL = "3"
Private Const CONST_SERVICE_OPTION_UNDO_CANCEL = "4"
Private Const CONST_SERVICE_OPTION_PARTIAL_CANCEL = "5"
Private Const CONST_SERVICE_OPTION_UNDO_PARTIAL_CANCEL = "6"
Private Const CONST_SERVICE_OPTION_CLOSE_AND_UPDATEREMARK = "7"

Private Const CONST_FLAG_FOR_REPAIR_R = "R"  '**** เพื่อซ่อม
Private Const CONST_FLAG_FOR_REPAIR_S = "S"  '**** เพื่อ stock

Private Const CONST_FLAG_FOR_REPAIR_R_NAME = "เบิกเพื่อซ่อม"
Private Const CONST_FLAG_FOR_REPAIR_S_NAME = "เบิกเพื่อ stock"

Private Const CONST_FLAG_FOR_JOB_LUBRICATE = "L"  '**** หล่อลื่น
Private Const CONST_FLAG_FOR_JOB_REPAIR = "R"     '**** ซ่อม

Private Const CONST_FLAG_SAME_ORG_YES = "Y"  '**** หน่วยงานเดียวกัน
Private Const CONST_FLAG_SAME_ORG_NO = "N"   '**** คนละหน่วยงาน

Private Const CONST_DOC_STATUS_OPEN = "O"
Private Const CONST_DOC_STATUS_APPROVE = "A"
Private Const CONST_DOC_STATUS_PURCHASE = "P"
Private Const CONST_DOC_STATUS_CLOSE = "C"
Private Const CONST_DOC_STATUS_CANCEL = "X"

Private Const CONST_DOC_STATUS_O = "รออนุมัติ"
Private Const CONST_DOC_STATUS_A = "อนุมัติ"
Private Const CONST_DOC_STATUS_P = "จัดซื้อ"
Private Const CONST_DOC_STATUS_C = "รับอะไหล่แล้ว"
Private Const CONST_DOC_STATUS_X = "ยกเลิก"

Private Const SERVICE_OPTION_ALL = "A"
Private Const SERVICE_OPTION_STOCK = "S"
Private Const SERVICE_OPTION_REPAIR = "R"
Private Const SERVICE_OPTION_LUBRICATE = "L"
Private Const SERVICE_OPTION_STOCK_STOREHOUSE = "H"

Private Const CONST_FLAG_PARTIAL_REC_NAME = "(รับอะไหล่บางส่วน)"

Private Const CONST_PART_TYPE_CODE_COMPONENT = "09"

Private Const CONST_FREESYMBOL = "-"
Private Const CONST_FREESYMBOL_ID = -1
Private Const CONST_FREESYMBOL_NAME = "ไม่กำหนดระบบ"

'*********** ARRAY ************
Private mCArray1 As CGrdArray
Private mCArray2 As CGrdArray
Private mCArray3 As CGrdArray
Private mCArray4 As CGrdArray

Private mCGridEx1 As CGridEX
Private mCGridEx2 As CGridEX
Private mCGridEx3 As CGridEX
Private mCGridEx4 As CGridEX

'*********** Mode *************
Private MainMode As Enum_ScrMode
Private OrderMode As Enum_ScrMode
Private DescMode As Enum_ScrMode
Private StatusMode As Enum_ScrMode

Private Const CONST_N_COL_COUNT = 13
Private Const CONST_N_PART_ORDER = 0
Private Const CONST_N_EQ_SYSTEM_CODE = 1
Private Const CONST_N_MAKE_CODE = 2
Private Const CONST_N_PART_CODE = 3
Private Const CONST_N_PART_NAME = 4
Private Const CONST_N_PART_TYPE_CODE = 5
Private Const CONST_N_UNIT_SHORT_NAME = 6
Private Const CONST_N_QUANTITY = 7
Private Const CONST_N_PART_ID = 8
Private Const CONST_N_EQ_SYSTEM_ID = 9
Private Const CONST_N_MAKE_NAME = 10
Private Const CONST_N_PART_TYPE_NAME = 11
Private Const CONST_N_EQ_SYSTEM_NAME = 12

Private Const CONST_M_COL_COUNT = 7
Private Const CONST_M_PART_ORDER = 0
Private Const CONST_M_DESC_SPECIES = 1
Private Const CONST_M_DESC_TYPE = 2
Private Const CONST_M_DESC_MODEL = 3
Private Const CONST_M_DESC_PART_NO = 4
Private Const CONST_M_DESC_OTHER = 5
Private Const CONST_M_DESC_CHECK = 6

Private Const CONST_P1_COL_COUNT = 28
Private Const CONST_P1_PART_ORDER = 0
Private Const CONST_P1_MAKE_CODE = 1
Private Const CONST_P1_PART_CODE = 2
Private Const CONST_P1_PART_NAME = 3
Private Const CONST_P1_PART_TYPE_CODE = 4
Private Const CONST_P1_UNIT_SHORT_NAME = 5
Private Const CONST_P1_QUANTITY = 6
Private Const CONST_P1_QUANTITY_STOCK = 7
Private Const CONST_P1_QUANTITY_NEW = 8
Private Const CONST_P1_UNIT_PRICE = 9
Private Const CONST_P1_TOTAL_PRICE = 10
Private Const CONST_P1_CREATE_USER = 11
Private Const CONST_P1_CREATE_DATETIME = 12
Private Const CONST_P1_PART_ID = 13
Private Const CONST_P1_EQ_SYSTEM_ID = 14
Private Const CONST_P1_EQ_SYSTEM_CODE = 15
Private Const CONST_P1_INV_D_ID = 16
Private Const CONST_P1_BUDGET_YEAR = 17
Private Const CONST_P1_RETURN_USER = 18
Private Const CONST_P1_RETURN_DATE = 19
Private Const CONST_P1_RETURN_QUANTITY = 20
Private Const CONST_P1_TMP_PART_ORDER = 21
Private Const CONST_P1_TMP_MAKE_CODE = 22
Private Const CONST_P1_TMP_PART_TYPE_CODE = 23
Private Const CONST_P1_TMP_UNIT_SHORT_NAME = 24
Private Const CONST_P1_TMP_PART_CODE = 25
Private Const CONST_P1_TMP_PART_NAME = 26
Private Const CONST_P1_TMP_QUANTITY = 27

Private Const CONST_P2_COL_COUNT = 29
Private Const CONST_P2_PART_ORDER = 0
Private Const CONST_P2_MAKE_CODE = 1
Private Const CONST_P2_PART_CODE = 2
Private Const CONST_P2_PART_NAME = 3
Private Const CONST_P2_PART_TYPE_CODE = 4
Private Const CONST_P2_UNIT_SHORT_NAME = 5
Private Const CONST_P2_QUANTITY = 6
Private Const CONST_P2_QUANTITY_STOCK = 7
Private Const CONST_P2_QUANTITY_NEW = 8
Private Const CONST_P2_REAL_QUANTITY = 9
Private Const CONST_P2_RETURN_QUANTITY = 10
Private Const CONST_P2_UNIT_PRICE = 11
Private Const CONST_P2_TOTAL_PRICE = 12
Private Const CONST_P2_RETURN_USER = 13
Private Const CONST_P2_RETURN_DATE = 14
Private Const CONST_P2_PART_ID = 15
Private Const CONST_P2_EQ_SYSTEM_ID = 16
Private Const CONST_P2_EQ_SYSTEM_CODE = 17
Private Const CONST_P2_INV_D_ID = 18
Private Const CONST_P2_BUDGET_YEAR = 19
Private Const CONST_P2_CREATE_USER = 20
Private Const CONST_P2_CREATE_DATETIME = 21
Private Const CONST_P2_TMP_PART_ORDER = 22
Private Const CONST_P2_TMP_MAKE_CODE = 23
Private Const CONST_P2_TMP_PART_TYPE_CODE = 24
Private Const CONST_P2_TMP_UNIT_SHORT_NAME = 25
Private Const CONST_P2_TMP_PART_CODE = 26
Private Const CONST_P2_TMP_PART_NAME = 27
Private Const CONST_P2_TMP_QUANTITY = 28

Private mPart_Req_ID As String
Private mOrg_ID As String
Private mFlagComponent As Boolean
Private mFlagOverHaul As Boolean
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mDOC_NO As String
Private mDOC_DATE As String
Private mPeriod As String
Private mBUDGET_YEAR As String
Private mFlag_For_Repair As String
Private mFLAG_FOR_JOB As String
Private mFlag_Same_Org As String
Private mFlagSameOrg As Boolean
Private mBudget_Equip_Type As String
Private mSERVICE_TABLE_ID As String
Private mP608 As String
Private mREPAIR_ORDER_ID As String
Private mP601 As String
Private mP405 As String
Private mDOH_ID As String
Private mDOH_NO As String
Private mEQ_MAKE_CODE As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_CODE As String
Private mEQ_MODEL_NAME As String
Private mDoc_Remark As String
Private mFlag_Return_Old As String
Private mPay_User As String
Private mPay_Date As String
Private mCancel_Remark As String
Private mDOC_STATUS As String
Private mPartReqDesc As String
Private mDoc_Status_Desc As String
Private mFlagPartial As Boolean
Private mFlag_Partial_Rec As String
Private mFlag_Partial_Close As String
Private mCREATE_USER As String
Private mCreate_Date As String
Private mUPDATE_USER As String
Private mUpdate_Date As String
Private mMake_ID As String
Private mPart_ID As String
Private mEq_system_id As String
Private mUnit_short_name As String
Private mService_option As String
Private mP608_No As String
Private mP608Date As String
Private mP104_No As String
Private mGetModelDetail As Boolean
Private mModelID As String
Private mModelCode As String
Private mServiceCode As String
Private mView As Boolean
Private bDoc_status_purchase As Boolean
Private blnGetPartInvtory2 As Boolean
Private mSystemCode As String
Private mRequestName As String
Private mRequestPosition As String
Private mRequestDate As String
Private mApproveName As String
Private mApprovePosition As String
Private mApproveDate As String
Private mP405StartDate As String
Private mCntPartPay As Integer

Private mBlnCanCloseProcument As Boolean

Private mFlagFormLoadComplete As Boolean
Private mFlagProcessByUser As Boolean
Private mFlagMakeCodeOK As Boolean
Private mFlagPartCodeOK As Boolean
Private mWarning As Boolean
Private bFromMenu As Boolean
Private mServiceTableID As String

'###############################################
'##                                              Property                                                   ##
'###############################################
Public Property Let SetIsWarning(pData As Boolean)
   mWarning = pData
End Property

Public Property Let SetFromMenu(pData As Boolean)
   bFromMenu = pData
End Property

Public Property Let ServiceTableID(pServiceTableID As String)
   mServiceTableID = pServiceTableID
End Property

Public Property Let RequestName(name As String)
   mRequestName = name
End Property

Public Property Let RequestPosition(position As String)
   mRequestPosition = position
End Property

Public Property Let ApproveName(name As String)
   mApproveName = name
End Property

Public Property Let ApprovePosition(position As String)
   mApprovePosition = position
End Property

Public Property Let DohNo(pStr As String)
On Error GoTo ErrHandle

   mDOH_NO = pStr

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_DohNo")
   err.Raise gErrhandler.LastErrNo, "PropLet_DohNo", gErrhandler.LastErrMsg
End Property

Public Property Let P608(pStr As String)
On Error GoTo ErrHandle

   mP608_No = pStr

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P608")
   err.Raise gErrhandler.LastErrNo, "PropLet_P608", gErrhandler.LastErrMsg
End Property

Public Property Let bGetModelDetail(pBln As Boolean)
On Error GoTo ErrHandle

   mGetModelDetail = pBln

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_bGetModelDetail")
   err.Raise gErrhandler.LastErrNo, "PropLet_bGetModelDetail", gErrhandler.LastErrMsg
End Property

Public Property Let ModelID(pStr As String)
On Error GoTo ErrHandle

   mModelID = pStr

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_ModelID")
   err.Raise gErrhandler.LastErrNo, "PropLet_ModelID", gErrhandler.LastErrMsg
End Property

Public Property Let ModelCode(pStr As String)
On Error GoTo ErrHandle

   mModelCode = pStr

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_ModelCode")
   err.Raise gErrhandler.LastErrNo, "PropLet_ModelCode", gErrhandler.LastErrMsg
End Property

Public Property Let ServiceCode(pStr As String)
On Error GoTo ErrHandle

   mServiceCode = pStr

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_ServiceCode")
   err.Raise gErrhandler.LastErrNo, "PropLet_ServiceCode", gErrhandler.LastErrMsg
End Property

Public Property Let bView(pBln As Boolean)
On Error GoTo ErrHandle

   mView = pBln

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_bView")
   err.Raise gErrhandler.LastErrNo, "PropLet_bView", gErrhandler.LastErrMsg
End Property

Public Property Let SetSystemCode(pCode As String)
   mSystemCode = pCode
End Property

Public Property Let P104(pStr As String)
On Error GoTo ErrHandle

   mP104_No = pStr

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P104")
   err.Raise gErrhandler.LastErrNo, "PropLet_P104", gErrhandler.LastErrMsg
End Property

'###############################################

Private Sub chkApprove_Click()
On Error GoTo ErrHandle

   If chkApprove.value = 1 Then
      lblApproveDate.Visible = True
      mskDate_approve.Visible = True
      cmdDate_approve.Visible = True
   Else
      lblApproveDate.Visible = False
      mskDate_approve.Visible = False
      cmdDate_approve.Visible = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkComponent_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   For i = 1 To mCArray1.ItemCount
      If mCArray1(i, CONST_N_PART_TYPE_CODE) <> CONST_PART_TYPE_CODE_COMPONENT Then
         MsgBox GetMsg(Invalid_Data, "ประเภทวัสดุ", "  รายการเบิกอะไหล่ต้องไม่มีประเภทพัสดุอื่นๆ  นอกจาก Component  จึงจะเลือก เบิกเฉพาะ Component ได้"), vbExclamation, MSG_TITLE_EXCLAMATION
         chkComponent.value = 0
         Me.Enabled = True
         If grdData1.Enabled Then
            grdData1.SetFocus
            grdData1.row = i
         End If
         GoTo BEFORE_EXIT
      End If
   Next i
   
   If chkComponent.value = 1 And MainMode = Add Then
      optSame_org_N.value = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkComponent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkPartial_cancel2_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   chkPartial_close.value = 0

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkPartial_cancel2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkPartial_close_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   chkPartial_cancel2.value = 0

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkPartial_close_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkReceive_Click()
On Error GoTo ErrHandle

   If chkReceive.value = vbChecked Then
      lblReceiveDate.Visible = True
      mskDate_Receive.Visible = True
      cmdDate_Receive.Visible = True
   Else
      lblReceiveDate.Visible = False
      mskDate_Receive.Visible = False
      cmdDate_Receive.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkReceive_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_desc_Click()
On Error GoTo ErrHandle

   DescMode = Add
   Call ClearDataDesc_Detail
   Call Case_AddDataDesc
   Call SetTextDesc(True)
   grdData2.Enabled = False
   mLock.UnlockUI
   If txtDesc_part_order.Enabled Then txtDesc_part_order.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_desc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearDataDesc_Detail()
On Error GoTo ErrHandle

   txtDesc_part_order.Text = ""
   txtdesc_model.Text = ""
   txtDesc_other.Text = ""
   txtDesc_part_no.Text = ""
   txtDesc_species.Text = ""
   txtDesc_type.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataDesc_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearDataDesc_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextDesc(bdata As Boolean)
On Error GoTo ErrHandle

   If bdata = False Then
      txtdesc_model.Locked = True
      txtDesc_other.Locked = True
      txtDesc_part_no.Locked = True
      txtDesc_part_order.Locked = True
      txtDesc_species.Locked = True
      txtDesc_type.Locked = True
   Else
      txtdesc_model.Locked = False
      txtDesc_other.Locked = False
      txtDesc_part_no.Locked = False
      txtDesc_part_order.Locked = False
      txtDesc_species.Locked = False
      txtDesc_type.Locked = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextDesc")
   err.Raise gErrhandler.LastErrNo, "SetTextDesc", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddDataDesc()
On Error GoTo ErrHandle

   cmdAdd_desc.Enabled = False
   cmdEdit_desc.Enabled = True
   cmdDel_desc.Enabled = True
   cmdEdit_desc.Caption = "บันทึกรายการ"
   cmdDel_desc.Caption = "ยกเลิกรายการ"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataDesc")
   err.Raise gErrhandler.LastErrNo, "Case_AddDataDesc", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_part_Click()
On Error GoTo ErrHandle

   OrderMode = Add
   Call ClearDataOrder_Detail
   Call Case_AddDataOrder
   Call SetTextOrder(True)
   Call SetEQ_System
   grdData1.Enabled = False
   mLock.UnlockUI
   If txtPart_order.Enabled Then txtPart_order.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_part_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel3_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   StatusMode = Ready
   Call ClearAllData
   mDOC_NO = Trim$(txtDoc_no.Text)
   If Not GetMainData(1) Then
      mBlnCanCloseProcument = False
      GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI
   MainMode = Ready
   StatusMode = Ready
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call SetOrderMode
   Call SetDescMode
   Call SetButtonEvent
   Call SetStatusMode
   Call FillDataGrdData1
   Call FillDataGrdData2
   Call FillDataGrdData4
   Call SetCheckStatus
   Call SetBCheck(False)
   cmdSave3.Caption = "แก้ไข"
   cmdCloseProcument.Caption = "ปิดใบเบิก"
   cmdCancel3.Visible = False
   Call SetCmdCloseProcument(True)
   mLock.UnlockUI
   If txtDoc_no.Enabled Then txtDoc_no.SetFocus
   GoTo BEFORE_EXIT:

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCloseProcument_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If StatusMode = Ready Then
      StatusMode = Edit
      cmdCancel3.Visible = True
      cmdCancel3.Enabled = True
      cmdCloseProcument.Caption = "บันทึกรายการ"
      cmdCancel3.Caption = "ยกเลิกรายการ"
      txtReturn_remark.Locked = False
   Else
      If Not CloseProcument Then
         cmdCloseProcument.Caption = "บันทึกรายการ"
         cmdCancel3.Caption = "ยกเลิกรายการ"
         cmdCancel3.Visible = True
         cmdCancel3.Enabled = True
         GoTo BEFORE_EXIT:
      End If
      If Not GetMainData(1) Then
         mBlnCanCloseProcument = False
         GoTo BEFORE_EXIT
      End If
      cmdCloseProcument.Caption = "ปิดใบเบิก"
      cmdCancel3.Visible = False
      MainMode = Ready
      StatusMode = Ready
      Call SetMode(Me, MainMode)
      Call SetOrderMode
      Call SetButtonEvent
      Call SetStatusMode
      Call FillDataGrdData1
      Call FillDataGrdData2
      Call FillDataGrdData4
      Call SetCheckStatus
      Call SetBCheck(False)
         
      Call SetCmdCloseProcument(True)
         
      txtReturn_remark.Locked = True
      mLock.UnlockUI
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCloseProcument_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCopy_part_Click()
On Error GoTo ErrHandle

   If Not CopyPart Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray1.ItemCount > 0 Then
      Call SetTextOrder(True)
   Else
      Call SetTextOrder(False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Approve_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_approve)
   With mskDate_approve
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_approve_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Receive_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_Receive)
   With mskDate_Receive
     If .Visible And .Enabled Then .SetFocus
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Receive_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Request_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_Request)
   With mskDate_Request
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Request_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDel_desc_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim iRow As Long

   '************** Mode add **********
   If DescMode = Add Then
      cmdEdit_desc.Caption = "แก้ไขรายการ"
      cmdDel_desc.Caption = "ลบรายการ"
      cmdSave.Enabled = True
      cmdCancel.Enabled = True
      Call ClearDataDesc_Detail
      Call SetDescMode
      Call FillDataGrdData2
      DescMode = Initial
      mLock.UnlockUI
      If txtDesc_part_order.Enabled Then txtDesc_part_order.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   '************** Mode Delete **********
   If grdData2.row > 0 Then
      If mCArray2.ItemCount > 0 Then
         iRow = grdData2.row
         If MsgBox(GetMsg(Delete_Data_Confirm, "รายการอะไหล่"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         mCArray2.Remove grdData2.RowIndex(grdData2.row)
         mCGridEx2.Rebind
         '            cmdEq_Sysytem_Code.Enabled = False
         If grdData2.ItemCount > 0 Then
            grdData2.row = iRow
         End If
         Call SetDescMode
         Call FillDataGrdData2
      End If
   End If

BEFORE_EXIT:
   grdData1.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_part_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDel_Part_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim iRow As Long

   '************** Mode add **********
   If OrderMode = Add Then
      cmdEdit_part.Caption = "แก้ไขรายการ"
      cmdDel_part.Caption = "ลบรายการ"
      cmdSave.Enabled = True
      cmdCancel.Enabled = True
      Call ClearDataOrder_Detail
      Call SetOrderMode
      Call FillDataGrdData1
      '         cmdEq_Sysytem_Code.Enabled = False
      OrderMode = Initial
      mLock.UnlockUI
      If txtPart_order.Enabled Then txtPart_order.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   '************** Mode Delete **********
   If grdData1.row > 0 Then
      If mCArray1.ItemCount > 0 Then
         iRow = grdData1.row
         If MsgBox(GetMsg(Delete_Data_Confirm, "รายการอะไหล่ที่ใช้"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         Call DeleteOrder
         Call clear_Check_Grid2
         mCArray1.Remove grdData1.RowIndex(grdData1.row)
         mCGridEx1.Rebind
         '            cmdEq_Sysytem_Code.Enabled = False
         If grdData1.ItemCount > 0 Then
            grdData1.row = iRow
         End If
         Call SetOrderMode
         Call FillDataGrdData1
         mCGridEx2.Rebind
         Call FillDataGrdData2
      End If
   End If

BEFORE_EXIT:
   grdData1.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_part_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบเบิก"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call FillDataGrdData1
   Call FillDataGrdData2
   Call FillDataGrdData4
   Call SetOrderMode
   Call SetDescMode
   txtDoc_no.Text = ""
   mFlagOverHaul = False
   mLock.UnlockUI
   If txtDoc_no.Enabled Then txtDoc_no.SetFocus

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

Private Sub cmdDoc_date_Click()
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDoc_date)
   With mskDoc_date
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_desc_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   '************** Mode add **********
   If DescMode = Add Then
      If Not Validate_DescDetail(True) Then GoTo BEFORE_EXIT
      Call Add_Data_To_GridDesc(True)
      '      cmdAdd.Enabled = cBoolTag(cmdAdd.Tag)
      Call ClearDataDesc_Detail
      mLock.UnlockUI
      If txtDesc_part_order.Enabled Then txtDesc_part_order.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '************** Mode Edit **********
   If Not Validate_DescDetail(False) Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridDesc(False)
   '   cmdEq_Sysytem_Code.Enabled = False
   
BEFORE_EXIT:
   grdData2.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_desc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_DescDetail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim sFormat As String
   Dim i As Long

   Validate_DescDetail = False
   
   If Not Validate_Desc_Eq Then
      GoTo BEFORE_EXIT
   End If
   
   'If blncmdAdd Then
   For i = 0 To mCArray2.ItemCount
      If Val(mCArray2.data(i, CONST_M_PART_ORDER)) = Val(Trim$(txtDesc_part_order.Text)) Then
         If Not blncmdAdd Then
            If i = grdData2.RowIndex(grdData2.row) Then
               Validate_DescDetail = True
               Exit Function
            End If
         End If
         MsgBox GetMsg(Duplicate_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtDesc_part_order.Enabled Then txtDesc_part_order.SetFocus
         GoTo BEFORE_EXIT
      End If
   Next i
   ' End If

   Validate_DescDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DescDetail")
   err.Raise gErrhandler.LastErrNo, "Validate_DescDetail", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_part_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   '************** Mode add **********
   If OrderMode = Add Then
      If Not Validate_OrderDetail(True) Then GoTo BEFORE_EXIT
      If Not GetPartInvtory Then GoTo BEFORE_EXIT
      Call Add_Data_To_GridOrder(True)
      Call ClearDataOrder_Detail
      Call SetEQ_System
      mLock.UnlockUI
      If txtPart_order.Enabled Then txtPart_order.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '************** Mode Edit **********
   If Not Validate_OrderDetail(False) Then GoTo BEFORE_EXIT
   If Not GetPartInvtory Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridOrder(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_part_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Desc_Eq() As Boolean
On Error GoTo ErrHandle

   Dim iRow As Long

   Validate_Desc_Eq = False
   
   If Len(Trim$(txtDesc_part_order.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDesc_part_order.Enabled Then
         txtDesc_part_order.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(Trim$(txtDesc_part_order.Text)) Then
         MsgBox GetMsg(Invalid_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtDesc_part_order.Enabled Then
            txtDesc_part_order.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Val(txtDesc_part_order.Text) = 0 Then
         MsgBox GetMsg(Invalid_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtDesc_part_order.Enabled Then
            txtDesc_part_order.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Val(txtDesc_part_order.Text) > mCArray1.ItemCount Then
         MsgBox GetMsg(Invalid_Data, "ลำดับที", vbNewLine & "มากกว่าลำดับที่ในรายการหลัก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtDesc_part_order.Enabled Then
            txtDesc_part_order.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
   End If

   If Len(Trim$(txtDesc_species.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชนิด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDesc_species.Enabled Then
         txtDesc_species.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_Desc_Eq = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Desc_Eq")
   err.Raise gErrhandler.LastErrNo, "Validate_Desc_Eq", gErrhandler.LastErrMsg
End Function

Private Function Validate_OrderDetail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim sFormat As String
   Dim i As Long
   Dim target As Long

   '############# Modifly 09/12/2004 ################

   Validate_OrderDetail = False
   target = grdData1.RowIndex(grdData1.row)
   
   If Not Validate_Order_Eq(blncmdAdd) Then
      GoTo BEFORE_EXIT
   End If
   
   If blncmdAdd Then
      If CheckPartIdAlreadyInGrid(mPart_ID) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "รายการอะไหล่ที่ใช้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPart_code.Enabled Then txtPart_code.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If CheckPartIdAlreadyInGrid(mPart_ID, target) Then
         MsgBox GetMsg(Duplicate_Data, "รายการอะไหล่ที่ใช้"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPart_code.Enabled Then
            txtPart_code.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If optFor_repair_S.value = True And OptStock_Lubricate.value = True Then
      If txtPart_type_code.Text = CONST_PART_TYPE_CODE_COMPONENT Then
         MsgBox GetMsg(Invalid_Data, "รายการอะไหล่ที่ใช้", " เนื่องจาก การเบิกเพื่อ Stock (เข้าโรงงาน/หน่วยหล่อลื่น) ไม่สามารถเบิกอะไหล่ที่เป็นประเภท Component ได้"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPart_code.Enabled Then
            txtPart_code.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_OrderDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_OrderDetail")
   err.Raise gErrhandler.LastErrNo, "Validate_OrderDetail", gErrhandler.LastErrMsg
End Function

Private Function ChkOrderBefore_change(ByVal blnAdd As Boolean, ByVal sInputOrder As String) As Boolean
On Error GoTo ErrHandle

   Dim iRow As Long, i As Long
   Dim sMaxOrder As String
   ChkOrderBefore_change = False

   sMaxOrder = 0
   For i = 1 To mCArray1.ItemCount
      If Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) > Val(sMaxOrder) Then
         sMaxOrder = Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)
      End If
   Next

   If blnAdd Then  ' เพิ่มใหม่
      If Val(sInputOrder) > Val(sMaxOrder) Then
         If (Val(sInputOrder) - Val(sMaxOrder)) > 1 Then
            ChkOrderBefore_change = False
            Exit Function
         End If
      Else
         If Val(sInputOrder) = 0 Then
            ChkOrderBefore_change = False
            Exit Function
         End If
      End If
   Else 'แก้ไข
      If Val(sInputOrder) > Val(sMaxOrder) Then
         ChkOrderBefore_change = False
         Exit Function
      End If
   End If

   ChkOrderBefore_change = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkOrderBefore_change")
   err.Raise gErrhandler.LastErrNo, "ChkOrderBefore_change", gErrhandler.LastErrMsg
End Function

Private Function Validate_Order_Eq(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle

   Validate_Order_Eq = False
   
   If Len(Trim$(txtPart_order.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPart_order.Enabled Then
         txtPart_order.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(Trim$(txtPart_order.Text)) Then
         MsgBox GetMsg(Invalid_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPart_order.Enabled Then
            txtPart_order.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Val(txtPart_order.Text) = 0 Then
         MsgBox GetMsg(Invalid_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPart_order.Enabled Then
            txtPart_order.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      '############# Modifly 07/10/2547 #####################
      If Not ChkOrderBefore_change(blncmdAdd, Trim$(txtPart_order.Text)) Then
         MsgBox GetMsg(Invalid_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPart_order.Enabled Then
            txtPart_order.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
   End If
   
   If Len(Trim$(txtEq_system_no.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEq_system_no.Enabled Then
         txtEq_system_no.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEq_system_name.Text)) = 0 Then
      If Not GetEq_System Then
         MsgBox GetMsg(Invalid_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtEq_system_no.Enabled Then
            txtEq_system_no.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(Trim$(txtMake_code.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMake_code.Enabled Then
         txtMake_code.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMake_name.Text)) = 0 Then
      If Not GetMake_Name Then
         MsgBox GetMsg(Invalid_Data, "ยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtMake_code.Enabled Then
            txtMake_code.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนที่ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtQuantity.Enabled Then
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(Trim$(txtQuantity.Text)) Then
         MsgBox GetMsg(Invalid_Data, "จำนวนที่ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtQuantity.Enabled Then
            txtQuantity.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If CLng(txtQuantity.Text) = 0 Then
         MsgBox GetMsg(Invalid_Data, "จำนวนที่ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtQuantity.Enabled Then
            txtQuantity.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtPart_code.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPart_code.Enabled Then
         txtPart_code.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPart_name.Text)) = 0 Then
      If Not GetPart_Name Then
         MsgBox GetMsg(Invalid_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPart_code.Enabled Then
            txtPart_code.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   Validate_Order_Eq = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Order_Eq")
   err.Raise gErrhandler.LastErrNo, "Validate_Order_Eq", gErrhandler.LastErrMsg
End Function

Private Sub cmdEq_system_id_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SelectID
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_system_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectID()
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim strName As String
   
   frmEMSS411s.EQ_SYSTEM_LEVEL = "1"
   frmEMSS411s.show vbModal
   strID = frmEMSS411s.EQ_ID
   strCode = frmEMSS411s.EQ_Code
   strName = frmEMSS411s.EQ_Name
   Unload frmEMSS411s
   If Len(strID) = 0 Or Len(strCode) = 0 Or Len(strName) = 0 Then
      GoTo BEFORE_EXIT
   End If
   txtEq_system_no.Text = strCode
   txtEq_system_name.Text = strName
   mEq_system_id = strID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Sub

Private Sub cmdMachineBrandID_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpPartCode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineBrandID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpPartCode()
On Error GoTo ErrHandle

   Dim frm As frmEMSS831
   Dim mCollect As clsPart
   Set frm = New frmEMSS831
   Set mCollect = New clsPart
   
   frm.gMakeCode = Trim$(txtMake_code.Text)
   frm.gRegisterdPart = True
   
   If chkComponent.value = 1 Then
      frm.gPartTypeCode = CONST_PART_TYPE_CODE_COMPONENT
   Else
      frm.gPartTypeCode = ""
   End If
   
   frm.gFlagFuel = "N"
   
   frm.show vbModal
   
   If frm.gConfirm Then
      Set mCollect = frm.gClsPart
      txtMake_code.Text = mCollect.MakeCode
      txtMake_name.Text = mCollect.MakeName
      txtPart_code.Text = mCollect.PartCode
      txtPart_name.Text = mCollect.PartName
      txtPart_type_code.Text = mCollect.PartTypeCode
      txtPart_type_name.Text = mCollect.PartTypeName
      mMake_ID = mCollect.MakeID
      mPart_ID = mCollect.PartID
      mUnit_short_name = mCollect.UnitName
      
      Unload frm
      mLock.UnlockUI
      If txtPart_code.Enabled Then txtPart_code.SetFocus
      mFlagPartCodeOK = True
      mFlagMakeCodeOK = True
      '      SendKeys "{ENTER}"
   Else
      Unload frm
   End If

BEFORE_EXIT:
   If Not mCollect Is Nothing Then Set mCollect = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not mCollect Is Nothing Then Set mCollect = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpPartCode")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpPartCode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDoc_no_Click()
On Error GoTo ErrHandle

   If Not SelectDOC Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdP601_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOC() As Boolean
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Function
   End If
   
   Dim frm As frmEMSS333s
   
   Set frm = New frmEMSS333s
   
   frm.show vbModal
   If frm.gConfirm Then
      Call ClearAllData
      txtDoc_no.Text = frm.DOC_NO
      If Not GetMainData(1) Then
         mBlnCanCloseProcument = False
         GoTo BEFORE_EXIT
      End If
      mLock.UnlockUI
      MainMode = Ready
      StatusMode = Ready
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      Call SetOrderMode
      Call SetDescMode
      Call SetButtonEvent
      Call SetStatusMode
      Call FillDataGrdData1
      Call FillDataGrdData2
      Call FillDataGrdData4
      Call SetCheckStatus
      Call SetBCheck(False)
         
      Call SetCmdCloseProcument(True)
         
      If bDoc_status_purchase = True Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      End If
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOC")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function CopyPart() As Boolean
On Error GoTo ErrHandle

   Dim DocNo As String
   Dim n As Long
   
   CopyPart = False
   
   If Not mLock.lockUI Then
      Exit Function
   End If
   
   frmEMSS333s.FlagComponent = IIf(chkComponent.value, True, False)
   frmEMSS333s.show vbModal
   If frmEMSS333s.gConfirm Then
      DocNo = Trim$(frmEMSS333s.DOC_NO)
      n = grdData1.ItemCount
      Call GetPartData(DocNo)
      If n = 0 And grdData1.ItemCount > 0 Then
         grdData1.Enabled = True
         cmdEdit_part.Enabled = True
         cmdDel_part.Enabled = True
      End If
   End If
   Unload frmEMSS333s
   
   CopyPart = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOC")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function GetPartData(ByVal DocNo As String) As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRow As Long
   Dim RecordCount As Long
   Dim i As Long

   lngSin = gSASc.SASDAlloc

   strServiceName = "E3_GetPartReq"
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", DocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   RecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_N"))
   ReDim pData(CONST_N_COL_COUNT - 1) As String

   For i = 1 To RecordCount
      lngRow = i - 1
      pData(CONST_N_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_ID_N", lngRow)
      If Not CheckPartIdAlreadyInGrid(pData(CONST_N_PART_ID)) Then
         pData(CONST_N_PART_ORDER) = mCArray1.ItemCount + 1
         pData(CONST_N_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE_N", lngRow)
         pData(CONST_N_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE_N", lngRow)
         pData(CONST_N_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME_N", lngRow)
         pData(CONST_N_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE_N", lngRow)
         pData(CONST_N_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME_N", lngRow)
         pData(CONST_N_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_N", lngRow), 0, True)
         pData(CONST_N_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID_N", lngRow)
         pData(CONST_N_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE_N", lngRow)
         pData(CONST_N_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME_N", lngRow)
         pData(CONST_N_PART_TYPE_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_NAME_N", lngRow)
         pData(CONST_N_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME_N", lngRow)
         mCArray1.Add pData
      End If
   Next i

   mCGridEx1.Rebind
   
   GetPartData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPartData")
   err.Raise gErrhandler.LastErrNo, "GetPartData", gErrhandler.LastErrMsg
End Function

Private Function GetMainData(ByVal serviceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim selFormatMask As String
   Dim mRecordCount As Long
   Dim lstock As Long
   Dim lnew As Long
   Dim lreturn As Long
   Dim dUnit As Double
   Dim TempDate As String
   Dim KeyPart_ID As Long
   Dim tmp_part_id As Long
   Dim pData() As String
   Dim bchkData As Boolean
   Dim strForJob As String
   Dim strForRepair As String
   Dim strStockType As String

   GetMainData = False

   strServiceName = "E3_GetPartReq"

   mCArray1.Clear
   mCGridEx1.Rebind
   
   mCArray2.Clear
   mCGridEx2.Rebind
   
   mCArray3.Clear
   mCGridEx3.Rebind
   
   mCArray4.Clear
   mCGridEx4.Rebind
   
   bDoc_status_purchase = False
   
   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDoc_no.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
   
   If serviceOption = "1" Then
      bchkData = True
      
      If Not SASDShow_Return_Get(gSASc, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Select Case gFlagForJob
         Case FLAG_FOR_JOB_LUBRICATE_FLAG
            If SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR") = CONST_FLAG_FOR_REPAIR_R Then
               If SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB") <> FLAG_FOR_JOB_LUBRICATE_FLAG Then
                  bchkData = False
               End If
            Else
               If SASDGetValue(gSASc, lngSout, "FLAG_STOCK_TYPE") <> gConst_STOCK_LUBRICATE Then
                  bchkData = False
               End If
            End If
         Case FLAG_FOR_JOB_REPAIR_FLAG
            If SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR") = CONST_FLAG_FOR_REPAIR_R Then
               If SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB") <> FLAG_FOR_JOB_REPAIR_FLAG Then
                  bchkData = False
               End If
            Else
               If SASDGetValue(gSASc, lngSout, "FLAG_STOCK_TYPE") <> gConst_STOCK_LUBRICATE Then
                  bchkData = False
               End If
            End If
         Case CONST_FLAG_FOR_REPAIR_S
            If SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR") = CONST_FLAG_FOR_REPAIR_S Then
               If SASDGetValue(gSASc, lngSout, "FLAG_STOCK_TYPE") <> gConstSTOCK_E7 Then
                  bchkData = False
               End If
            Else
               bchkData = False
            End If
      End Select
      
      If SASDGetValue(gSASc, lngSout, "FLAG_OVERHAUL") = "Y" Then
         mFlagOverHaul = True
         chkOvh.value = checked
      Else
         mFlagOverHaul = False
         chkOvh.value = Unchecked
      End If
      
      strForJob = SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB")
      strForRepair = SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR")
      strStockType = SASDGetValue(gSASc, lngSout, "FLAG_STOCK_TYPE")
      
      If gFlagForJob <> "A" Then
         If SystemCode = CONST_SYSTEM_CODE_E3 Then
            If (strForJob <> SERVICE_OPTION_LUBRICATE And strForJob <> SERVICE_OPTION_STOCK) Then
               MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานหล่อลื่นหรืองานเพื่อ stock(เข้าโรงงาน) เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
               GoTo BEFORE_EXIT
            End If
            If mFlagOverHaul Then
               MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานหล่อลื่นหรืองานเพื่อ stock(เข้าโรงงาน) ที่ไม่ใช่เบิกเพื่อซ่อมปรับปรุงสภาพ เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
               GoTo BEFORE_EXIT
            End If
         ElseIf SystemCode = CONST_SYSTEM_CODE_E4 Then
            If strForRepair = CONST_FLAG_FOR_REPAIR_R And (strForJob <> SERVICE_OPTION_REPAIR And strForJob <> SERVICE_OPTION_STOCK) Then
               MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานซ่อมบำรุงหรืองานเพื่อ stock(เข้าโรงงาน) เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
               GoTo BEFORE_EXIT
            ElseIf strForRepair = CONST_FLAG_FOR_REPAIR_S And strStockType <> gConst_STOCK_LUBRICATE Then
               MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานซ่อมบำรุงหรืองานเพื่อ stock(เข้าโรงงาน) เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
               GoTo BEFORE_EXIT
            End If
         ElseIf SystemCode = CONST_SYSTEM_CODE_E7 And strForJob <> SERVICE_OPTION_STOCK_STOREHOUSE Then
            MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานเพื่อ stock(เข้าคลัง) เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      End If
      
      If strForRepair = "S" Then
         If strStockType <> "2" Then
            MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานหล่อลื่นหรืองานเพื่อ stock(เข้าโรงงาน) ที่ไม่ใช่เบิกเพื่อซ่อมปรับปรุงสภาพ เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      End If
      
      If bchkData = False Then
         MsgBox GetMsg(No_Data_Found, "เลขที่ พ.1-04"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtDoc_no.Enabled Then
            txtDoc_no.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      mPart_Req_ID = Val(SASDGetValue(gSASc, lngSout, "PART_REQ_ID"))
      mOrg_ID = Val(SASDGetValue(gSASc, lngSout, "ORG_ID"))
      If SASDGetValue(gSASc, lngSout, "ORG_ID") = "Y" Then
         mFlagComponent = True
      Else
         mFlagComponent = False
      End If
      
      mORG_CODE_SCODE = SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE")
      mOrg_Name = SASDGetValue(gSASc, lngSout, "ORG_NAME")
      mDOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")
      txtDoc_no.Text = mDOC_NO
      mskDoc_date.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
      txtPeriod.Text = SASDGetValue(gSASc, lngSout, "PERIOD")
      mBUDGET_YEAR = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
      txtYear.Text = gSASc.SASDGetValue(lngSout, "BUDGET_YEAR")
      
      If SASDGetValue(gSASc, lngSout, "FLAG_CAN_CLOSE_PROCUMENT") = "Y" Then
         mBlnCanCloseProcument = True
      Else
         mBlnCanCloseProcument = False
      End If
      
      Select Case SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR")
         Case CONST_FLAG_FOR_REPAIR_R
            fraCaseStock.Visible = False
            Frame11.Visible = True
            Label1.Visible = True
            MskMachineID.Visible = True
            optFor_repair_R.value = True
            optFor_repair_S.value = False
         
            Select Case SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB")
               Case CONST_FLAG_FOR_JOB_LUBRICATE
            
                  optFor_job_L.value = True
                  optFor_job_R.value = False
                  Frame6.Visible = False
                  Frame7.Visible = True
               Case CONST_FLAG_FOR_JOB_REPAIR
                  optFor_job_L.value = False
                  optFor_job_R.value = True
                  Frame6.Visible = True
                  Frame7.Visible = False
            End Select

         Case CONST_FLAG_FOR_REPAIR_S
            Frame11.Visible = False
            Label1.Visible = False
            MskMachineID.Visible = False
            optFor_repair_R.value = False
            optFor_repair_S.value = True
            optFor_job_L.value = True
            optFor_job_R.value = False
            Frame6.Visible = False
            Frame7.Visible = False
            fraCaseStock.Visible = True
            
            If SASDGetValue(gSASc, lngSout, "FLAG_STOCK_TYPE") = gConstSTOCK_E7 Then
               OptStock_E7.value = True
               OptStock_Lubricate.value = False
            Else
               OptStock_E7.value = False
               OptStock_Lubricate.value = True
            End If
         
      End Select
      
      Select Case SASDGetValue(gSASc, lngSout, "FLAG_SAME_ORG")
         Case CONST_FLAG_SAME_ORG_YES
            mFlagSameOrg = True
            optSame_org_Y.value = True
            optSame_org_N.value = False
         Case CONST_FLAG_SAME_ORG_NO
            mFlagSameOrg = False
            optSame_org_Y.value = False
            optSame_org_N.value = True
      End Select
      
      Select Case SASDGetValue(gSASc, lngSout, "FLAG_COMPONENT")
         Case FLAG_COMPONENT_YES
            chkComponent.value = 1
         Case FLAG_COMPONENT_NO
            chkComponent.value = 0
      End Select
      
      mBudget_Equip_Type = SASDGetValue(gSASc, lngSout, "BUDGET_EQUIP_TYPE")
      txtP608.Text = SASDGetValue(gSASc, lngSout, "P608")
      mP608Date = ThaiDate(SASDGetValue(gSASc, lngSout, "P608_DATE"))
      mSERVICE_TABLE_ID = Val(SASDGetValue(gSASc, lngSout, "SERVICE_TABLE_ID"))
      txtP405.Text = SASDGetValue(gSASc, lngSout, "P405")
      mP405StartDate = ThaiDate(SASDGetValue(gSASc, lngSout, "P405_START_DATE"))
      mREPAIR_ORDER_ID = Val(SASDGetValue(gSASc, lngSout, "REPAIR_ORDER_ID"))
      txtP601.Text = SASDGetValue(gSASc, lngSout, "P601")
      
      Select Case SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR")
         Case CONST_FLAG_FOR_REPAIR_R
            mDOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
      
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               selFormatMask = gConstMachineMask9
            Else ' นอกเงินทุน
               selFormatMask = gConstMachineMask8
            End If
            MskMachineID.Text = FormatMask(gSASc.SASDGetValue(lngSout, "DOH_NO"), selFormatMask)
         Case CONST_FLAG_FOR_REPAIR_S
            mDOH_ID = ""
      
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               MskMachineID.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               MskMachineID.Text = gConstMachineFormat8
            End If
      End Select
      
      mEQ_MAKE_CODE = SASDGetValue(gSASc, lngSout, "EQ_MAKE_CODE")
      mEQ_MAKE_NAME = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
      mEQ_MODEL_CODE = SASDGetValue(gSASc, lngSout, "EQ_MODEL_CODE")
      mEQ_MODEL_NAME = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
      txtRemark.Text = SASDGetValue(gSASc, lngSout, "DOC_REMARK")
      
      cboRequestName.Text = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
      txtRequest_position.Text = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
      mskDate_Request.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "REQUEST_DATE"))
      
      cboApproveName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_NAME")
      txtApprove_position.Text = SASDGetValue(gSASc, lngSout, "APPROVE_POSITION")
      
      cboReceiveName.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_NAME")
      txtReceivePos.Text = SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION")
      TempDate = SASDGetValue(gSASc, lngSout, "RECEIVE_DATE")
      If Not TempDate = "" Then
         mskDate_Receive.Text = UserDateToThai(TempDate)
      Else
         mskDate_Receive.Text = gConstMskDate
      End If
      If Not mskDate_Receive.Text = gConstMskDate Then
         chkReceive.value = vbChecked
      Else
         chkReceive.value = vbUnchecked
      End If
      
      mPay_User = SASDGetValue(gSASc, lngSout, "PAY_USER")
      mPay_Date = UserDateToThai(SASDGetValue(gSASc, lngSout, "PAY_DATE"))
      txtReturn_remark.Text = SASDGetValue(gSASc, lngSout, "CANCEL_REMARK")
      mDOC_STATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
      mPartReqDesc = SASDGetValue(gSASc, lngSout, "PART_REQ_DESC")
      mDoc_Status_Desc = SASDGetValue(gSASc, lngSout, "DOC_STATUS_DESC")
      mFlag_Partial_Rec = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC")
      mFlag_Partial_Close = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_CLOSE")
      
      If mDOC_STATUS = CONST_DOC_STATUS_OPEN Then
         chkApprove.value = 0
         mskDate_approve.Text = gConstMskDate
      Else
         chkApprove.value = 1
         If SASDGetValue(gSASc, lngSout, "APPROVE_DATE") <> "" Then
            mskDate_approve.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "APPROVE_DATE"))
         End If
      End If
      
      If mFlag_Partial_Rec = "Y" Then
         mFlagPartial = True
      Else
         mFlagPartial = False
      End If
      
      '**************** แสดงสถานะ *****************
      If mFlag_Partial_Rec = "Y" Then
         lblStatus.Caption = "สถานะ - " & vbCrLf & GetDocStatus("B", mDOC_STATUS, mPartReqDesc, mFlagPartial, mFlagSameOrg)
      Else
         lblStatus.Caption = "สถานะ - " & GetDocStatus("B", mDOC_STATUS, mPartReqDesc, mFlagPartial, mFlagSameOrg)
      End If
   
      txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
      txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
      txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
      txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
      '*********** TAB 1 *************
      mRecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_N"))
      ReDim pData(CONST_N_COL_COUNT - 1) As String
   
      For i = 1 To mRecordCount
         lngRow = i - 1
   
         pData(CONST_N_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_N", lngRow)
         pData(CONST_N_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE_N", lngRow)
         pData(CONST_N_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE_N", lngRow)
         pData(CONST_N_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME_N", lngRow)
         pData(CONST_N_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE_N", lngRow)
         pData(CONST_N_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME_N", lngRow)
         pData(CONST_N_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_N", lngRow), 0, True)
         pData(CONST_N_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_ID_N", lngRow)
         pData(CONST_N_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID_N", lngRow)
         pData(CONST_N_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE_N", lngRow)
         pData(CONST_N_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME_N", lngRow)
         pData(CONST_N_PART_TYPE_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_NAME_N", lngRow)
         pData(CONST_N_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME_N", lngRow)
         
         mCArray1.Add pData
      Next i
   
      mCGridEx1.Rebind
      
      '************* TAB 2 *****************
      mRecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_M"))
      ReDim pData(CONST_M_COL_COUNT - 1) As String
   
      For i = 1 To mRecordCount
         lngRow = i - 1
   
         pData(CONST_M_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_M", lngRow)
         pData(CONST_M_DESC_SPECIES) = SASDGetValue_Array(gSASc, lngSout, "DESC_SPECIES_M", lngRow)
         pData(CONST_M_DESC_TYPE) = SASDGetValue_Array(gSASc, lngSout, "DESC_TYPE_M", lngRow)
         pData(CONST_M_DESC_MODEL) = SASDGetValue_Array(gSASc, lngSout, "DESC_MODEL_M", lngRow)
         pData(CONST_M_DESC_PART_NO) = SASDGetValue_Array(gSASc, lngSout, "DESC_PART_NO_M", lngRow)
         pData(CONST_M_DESC_OTHER) = SASDGetValue_Array(gSASc, lngSout, "DESC_OTHER_M", lngRow)
         
         mCArray2.Add pData
      Next i
   
      mCGridEx2.Rebind
      
      '************* TAB 3 *****************
      mRecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_P"))
      ReDim pData(CONST_P1_COL_COUNT - 1) As String
      KeyPart_ID = -1
      
      For i = 1 To mRecordCount
   
         lngRow = i - 1
         tmp_part_id = SASDGetValue_Array(gSASc, lngSout, "PART_ID_P", lngRow)
         If KeyPart_ID <> tmp_part_id Then
            pData(CONST_P1_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_P", lngRow)
            pData(CONST_P1_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE_P", lngRow)
            pData(CONST_P1_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE_P", lngRow)
            pData(CONST_P1_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME_P", lngRow)
            pData(CONST_P1_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE_P", lngRow)
            pData(CONST_P1_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME_P", lngRow)
            pData(CONST_P1_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_P", lngRow), 0, True)
         Else
            pData(CONST_P1_PART_ORDER) = ""
            pData(CONST_P1_MAKE_CODE) = ""
            pData(CONST_P1_PART_TYPE_CODE) = ""
            pData(CONST_P1_UNIT_SHORT_NAME) = ""
            pData(CONST_P1_PART_CODE) = ""
            pData(CONST_P1_PART_NAME) = ""
            pData(CONST_P1_QUANTITY) = ""
         End If
         
         pData(CONST_P1_TMP_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_P", lngRow)
         pData(CONST_P1_TMP_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE_P", lngRow)
         pData(CONST_P1_TMP_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE_P", lngRow)
         pData(CONST_P1_TMP_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME_P", lngRow)
         pData(CONST_P1_TMP_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE_P", lngRow)
         pData(CONST_P1_TMP_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME_P", lngRow)
         pData(CONST_P1_TMP_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "QUANTITY_P", lngRow)
         
         pData(CONST_P2_PART_ID) = tmp_part_id
         lstock = Val(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_STOCK_P", lngRow))
         pData(CONST_P1_QUANTITY_STOCK) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_STOCK_P", lngRow), 0, True)
         lnew = Val(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_NEW_P", lngRow))
         pData(CONST_P1_QUANTITY_NEW) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_NEW_P", lngRow), 0, True)
         
         dUnit = Val(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_P", lngRow))
         pData(CONST_P1_UNIT_PRICE) = Format_Number(CStr(dUnit), 2, True)
         pData(CONST_P1_TOTAL_PRICE) = Format_Number(CStr((lstock + lnew) * dUnit), 2, True)
         pData(CONST_P1_RETURN_USER) = SASDGetValue_Array(gSASc, lngSout, "RETURN_USER_P", lngRow)
         
         TempDate = Trim$(SASDGetValue_Array(gSASc, lngSout, "RETURN_DATE_P", lngRow))
         If Len(TempDate) > 0 Then
            pData(CONST_P1_RETURN_DATE) = UserDateToThai(TempDate)
         Else
            pData(CONST_P1_RETURN_DATE) = ""
         End If
         
         pData(CONST_P1_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_ID_P", lngRow)
         pData(CONST_P1_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID_P", lngRow)
         pData(CONST_P1_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE_P", lngRow)
         pData(CONST_P1_INV_D_ID) = SASDGetValue_Array(gSASc, lngSout, "INV_D_ID_P", lngRow)
         pData(CONST_P1_BUDGET_YEAR) = SASDGetValue_Array(gSASc, lngSout, "BUDGET_YEAR_P", lngRow)
         pData(CONST_P1_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER_P", lngRow)
         
         TempDate = Trim$(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME_P", lngRow))
         If Len(TempDate) > 0 Then
            pData(CONST_P1_CREATE_DATETIME) = UserDateToThai(TempDate)
         Else
            pData(CONST_P1_CREATE_DATETIME) = ""
         End If
         
         pData(CONST_P1_RETURN_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "RETURN_QUANTITY_P", lngRow), 0, True)
         KeyPart_ID = tmp_part_id
         mCArray3.Add pData
      Next i
   
      mCGridEx3.Rebind
      
      '************* TAB 4 *****************
      mCntPartPay = Val(gSASc.SASDGetValue(lngSout, "COUNT_PART_PAY"))
      mRecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_P"))
      ReDim pData(CONST_P2_COL_COUNT - 1) As String
      KeyPart_ID = -1
      
      For i = 1 To mRecordCount
   
         lngRow = i - 1
         tmp_part_id = SASDGetValue_Array(gSASc, lngSout, "PART_ID_P", lngRow)
         If KeyPart_ID <> tmp_part_id Then
            pData(CONST_P2_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_P", lngRow)
            pData(CONST_P2_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE_P", lngRow)
            pData(CONST_P2_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE_P", lngRow)
            pData(CONST_P2_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME_P", lngRow)
            pData(CONST_P2_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE_P", lngRow)
            pData(CONST_P2_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME_P", lngRow)
            pData(CONST_P2_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_P", lngRow), 0, True)
         Else
            pData(CONST_P2_PART_ORDER) = ""
            pData(CONST_P2_MAKE_CODE) = ""
            pData(CONST_P2_PART_TYPE_CODE) = ""
            pData(CONST_P2_UNIT_SHORT_NAME) = ""
            pData(CONST_P2_PART_CODE) = ""
            pData(CONST_P2_PART_NAME) = ""
            pData(CONST_P2_QUANTITY) = ""
         End If
         
         pData(CONST_P2_TMP_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_P", lngRow)
         pData(CONST_P2_TMP_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE_P", lngRow)
         pData(CONST_P2_TMP_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE_P", lngRow)
         pData(CONST_P2_TMP_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME_P", lngRow)
         pData(CONST_P2_TMP_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE_P", lngRow)
         pData(CONST_P2_TMP_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME_P", lngRow)
         pData(CONST_P2_TMP_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "QUANTITY_P", lngRow)
            
         pData(CONST_P2_PART_ID) = tmp_part_id
         lstock = Val(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_STOCK_P", lngRow))
         pData(CONST_P2_QUANTITY_STOCK) = lstock
         lnew = Val(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_NEW_P", lngRow))
         pData(CONST_P2_QUANTITY_NEW) = lnew
         lreturn = Val(SASDGetValue_Array(gSASc, lngSout, "RETURN_QUANTITY_P", lngRow))
         pData(CONST_P2_RETURN_QUANTITY) = lreturn
         pData(CONST_P2_REAL_QUANTITY) = (lstock + lnew) - lreturn
         dUnit = Val(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_P", lngRow))
         pData(CONST_P2_UNIT_PRICE) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_P", lngRow), 2, True)
         pData(CONST_P2_TOTAL_PRICE) = Format_Number(CStr(lreturn * dUnit), 2, True)
         pData(CONST_P2_RETURN_USER) = SASDGetValue_Array(gSASc, lngSout, "RETURN_USER_P", lngRow)
         
         TempDate = Trim$(SASDGetValue_Array(gSASc, lngSout, "RETURN_DATE_P", lngRow))
         If Len(TempDate) > 0 Then
            pData(CONST_P2_RETURN_DATE) = UserDateToThai(TempDate)
         Else
            pData(CONST_P2_RETURN_DATE) = ""
         End If
         
         pData(CONST_P2_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID_P", lngRow)
         pData(CONST_P2_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE_P", lngRow)
         pData(CONST_P2_INV_D_ID) = SASDGetValue_Array(gSASc, lngSout, "INV_D_ID_P", lngRow)
         pData(CONST_P2_BUDGET_YEAR) = SASDGetValue_Array(gSASc, lngSout, "BUDGET_YEAR_P", lngRow)
         pData(CONST_P2_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER_P", lngRow)
         TempDate = Trim$(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME_P", lngRow))
         If Len(TempDate) > 0 Then
            pData(CONST_P2_CREATE_DATETIME) = UserDateToThai(TempDate)
         Else
            pData(CONST_P2_CREATE_DATETIME) = ""
         End If
         KeyPart_ID = tmp_part_id
         mCArray4.Add pData
      Next i
   
      mCGridEx4.Rebind
   ElseIf serviceOption = "2" Then
   
      Call SASDShow_Return_Get(gSASc, lngSout, , , False)
      
      cboRequestName.Text = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
      txtRequest_position.Text = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
      cboApproveName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_NAME")
      txtApprove_position.Text = SASDGetValue(gSASc, lngSout, "APPROVE_POSITION")
   End If
   
   GetMainData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMainData")
   err.Raise gErrhandler.LastErrNo, "GetMainData", gErrhandler.LastErrMsg
End Function

Private Sub cmdMake_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpMakeCode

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

Private Sub ShowPopUpMakeCode()
On Error GoTo ErrHandle

   Dim frm As frmEMSS851
   Dim mCollect As clsMake
   Set frm = New frmEMSS851
   Set mCollect = New clsMake

   frm.show vbModal

   If frm.gConfirm Then
      Set mCollect = frm.gClsMake
      txtMake_code.Text = mCollect.MakeCode
      txtMake_name.Text = mCollect.MakeName
      mMake_ID = mCollect.MakeID
      Unload frm
      mLock.UnlockUI
      If txtMake_code.Enabled Then txtMake_code.SetFocus
      mFlagMakeCodeOK = True
      '   SendKeys "{ENTER}"
   Else
      Unload frm
   End If

BEFORE_EXIT:
   If Not mCollect Is Nothing Then Set mCollect = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not mCollect Is Nothing Then Set mCollect = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMakeCode")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpMakeCode", gErrhandler.LastErrMsg
End Sub

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF302
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(Trim$(txtDoc_no.Text), "DOC_NO")
   Call clsReport.AddParam(Trim$(gUser.ORG_ID), "ORG_ID")
   Call clsReport.AddParam(Trim$(gCurrBudgetEquipType), "BUDGET_EQUIP_TYPE")
    
   If Not clsReport.Prints(errcode) Then GoTo BEFORE_EXIT
   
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

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim errcode As Long

   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT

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

Private Sub cmdReturn_save_Click()
On Error GoTo ErrHandle

   Dim tmp As String
   Dim iRow As Long

   If Not mLock.lockUI Then
      Exit Sub
   End If

   iRow = grdData4.row
   tmp = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_RETURN_QUANTITY)
   
   If Not Validate_ReturnDetail Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridReturn
   If Not UpdateReturn Then
      mCArray4.data(grdData4.RowIndex(iRow), CONST_P2_RETURN_QUANTITY) = tmp
      mCGridEx4.Rebind
      grdData4.row = iRow
      txtReturn_quantity.Text = tmp
      GoTo BEFORE_EXIT:
   End If
   If GetMainData(1) Then
      MainMode = Ready
      StatusMode = Ready
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      Call SetOrderMode
      Call SetDescMode
      Call SetStatusMode
      Call SetButtonEvent
      Call FillDataGrdData1
      Call FillDataGrdData2
      Call FillDataGrdData4
      Call SetCheckStatus
      Call SetBCheck(False)
      
      Call SetCmdCloseProcument(True)
      
      If bDoc_status_purchase = True Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      End If
   Else
      mBlnCanCloseProcument = False
   End If
   If MainMode = Ready Then
      cmdAdd.Visible = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "'cmdReturn_save_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_ReturnDetail() As Boolean
On Error GoTo ErrHandle

   Dim sFormat As String
   Dim i As Long

   Validate_ReturnDetail = False
   
   If Len(Trim$(txtReturn_quantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนที่คืน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturn_quantity.Enabled Then
         txtReturn_quantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(Trim$(txtReturn_quantity.Text)) Then
         MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtReturn_quantity.Enabled Then
            txtReturn_quantity.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   i = Val(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_QUANTITY_NEW)) + Val(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_QUANTITY_STOCK))
   
   If i < Val(txtReturn_quantity.Text) Then
      MsgBox GetMsg(edit_Data_Fail, "จำนวนที่คืนมากว่าจำนวนที่จ่าย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturn_quantity.Enabled Then
         txtReturn_quantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Validate_ReturnDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_ReturnDetail")
   err.Raise gErrhandler.LastErrNo, "Validate_ReturnDetail", gErrhandler.LastErrMsg
End Function

Private Sub Add_Data_To_GridReturn()
On Error GoTo ErrHandle

   Dim iRow As Long
   
   iRow = grdData4.row
   mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_RETURN_QUANTITY) = Trim$(txtReturn_quantity.Text)
   mCGridEx4.Rebind
   grdData4.row = iRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridReturn")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridReturn", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave3_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If StatusMode = Ready Then
      StatusMode = Edit
      cmdCancel3.Visible = True
      cmdCancel3.Enabled = True
      cmdSave3.Caption = "บันทึกรายการ"
      cmdCancel3.Caption = "ยกเลิกรายการ"
      Call SetCheckStatus
   Else
      If Not CheckStatusPage3 Then
         StatusMode = Edit
         cmdCancel3.Visible = True
         cmdCancel3.Enabled = True
         cmdSave3.Caption = "บันทึกรายการ"
         cmdCancel3.Caption = "ยกเลิกรายการ"
         Call SetCheckStatus
         GoTo BEFORE_EXIT:
      End If
      If Not UpdateStatus Then
         cmdSave3.Caption = "บันทึกรายการ"
         cmdCancel3.Caption = "ยกเลิกรายการ"
         cmdCancel3.Visible = True
         cmdCancel3.Enabled = True
         GoTo BEFORE_EXIT:
      End If
      If Not GetMainData(1) Then
         mBlnCanCloseProcument = False
         GoTo BEFORE_EXIT
      End If
      cmdSave3.Caption = "แก้ไข"
      cmdCloseProcument.Caption = "ปิดใบเบิก"
      cmdCancel3.Visible = False
      MainMode = Ready
      StatusMode = Ready
      Call SetMode(Me, MainMode)
      Call SetOrderMode
      Call SetButtonEvent
      Call SetStatusMode
      Call FillDataGrdData1
      Call FillDataGrdData2
      Call FillDataGrdData4
      Call SetCheckStatus
      Call SetBCheck(False)
         
      Call SetCmdCloseProcument(True)
         
      mLock.UnlockUI
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CheckStatusPage3() As Boolean
On Error GoTo ErrHandle

   Dim bFlag As Boolean

   CheckStatusPage3 = False
   
   If mDOC_STATUS = gReqStatus.Close Then
      If (mFlag_Partial_Rec = gSTATUS_OK And mFlag_Partial_Close = gSTATUS_OK) Then
         If chkPartial_close.value = 0 Then    '*** 2.Undo Partial Close
            mService_option = CONST_SERVICE_OPTION_UNDO_PARTIAL_CLOSE
         Else
            MsgBox GetMsg(edit_Data_Fail, "การปิดใบเบิก ไม่ต้องการอะไหล่ที่ค้างจ่าย ไม่มีการเปลี่ยนสถานะ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If chkPartial_close.Enabled Then
               chkPartial_close.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If mDOC_STATUS = gReqStatus.Cancel Then
      If mFlag_Partial_Rec = gSTATUS_OK Then
         If chkPartial_cancel2.value = 0 Then    '*** 6.Undo Partial Cancel
            mService_option = CONST_SERVICE_OPTION_UNDO_PARTIAL_CANCEL
         Else
            MsgBox GetMsg(edit_Data_Fail, "การยกเลิก จ่ายผิดใบ ไม่มีการเปลี่ยนสถานะ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If chkPartial_cancel2.Enabled Then
               chkPartial_cancel2.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      Else
         If chkPartial_cancel1.value = 0 Then    '*** 4.Undo Cancel
            mService_option = CONST_SERVICE_OPTION_UNDO_CANCEL
         Else
            MsgBox GetMsg(edit_Data_Fail, "การยกเลิก ไม่ต้องการจัดซื้อ ไม่มีการเปลี่ยนสถานะ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If chkPartial_cancel1.Enabled Then
               chkPartial_cancel1.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   bFlag = False
   
   If mDOC_STATUS = gReqStatus.Approve Then
      If mFlag_Partial_Rec = gSTATUS_OK Then
         If chkPartial_close.value = 1 Then    '*** 1.Partial Close
            bFlag = True
            mService_option = CONST_SERVICE_OPTION_PARTIAL_CLOSE
         End If
         
         If chkPartial_cancel2.value = 1 Then    '*** 5.Partial Cancel
            bFlag = True
            mService_option = CONST_SERVICE_OPTION_PARTIAL_CANCEL
         End If
         
         If bFlag = False Then
            MsgBox GetMsg(edit_Data_Fail, "เอกสารไม่มีการเปลี่ยนสถานะ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If chkPartial_close.Enabled Then
               chkPartial_close.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      Else
         If chkPartial_cancel1.value = 1 Then    '*** 3.Cancel
            mService_option = CONST_SERVICE_OPTION_CANCEL
         Else
            MsgBox GetMsg(edit_Data_Fail, "การยกเลิก ไม่ต้องการจัดซื้อ ไม่มีการเปลี่ยนสถานะ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If chkPartial_cancel1.Enabled Then
               chkPartial_cancel1.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If chkPartial_complete.value = 1 Then
      mService_option = CONST_SERVICE_OPTION_CLOSE_AND_UPDATEREMARK
   End If
   
   CheckStatusPage3 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckStatusPage3")
   err.Raise gErrhandler.LastErrNo, "CheckStatusPage3", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not SelectDOC Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   Dim strDocDate As String
   Dim strDohNo As String
   Dim strDohId As String
   Dim blnSelect As Boolean
   
   frmEMSS332s.show vbModal
   
   blnSelect = frmEMSS332s.gSelect
   strDocNo = frmEMSS332s.DocNo
   strDocDate = frmEMSS332s.P608Date
   strDohNo = frmEMSS332s.DohNo
   strServiceOrderDetailID = frmEMSS332s.ServiceTalbleDetailID
      
   Unload frmEMSS332s

   If Not blnSelect Then
      GoTo BEFORE_EXIT
   End If
   
   txtP608.Text = strDocNo
   mP608Date = strDocDate
   MskMachineID.Text = strDohNo
   If Len(Trim$(txtP608.Text)) > 0 Then
      If Not MySearchP608 Then
         txtP608.Text = ""
         mP608Date = ""
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
            MskMachineID.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            MskMachineID.Text = gConstMachineFormat8
         End If
         mSERVICE_TABLE_ID = ""
         GoTo BEFORE_EXIT:
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectServiceTable")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdP405_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectP405 Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP601_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectP405() As Boolean
On Error GoTo ErrHandle

   SelectP405 = False
   
   frmEMSS422s.show vbModal
   If frmEMSS422s.Event_Select Then
      txtP405.Text = frmEMSS422s.REPAIR_ORDER_DOC_NO
      If Not MySearchP405 Then
         txtP405.Text = ""
         GoTo BEFORE_EXIT:
      End If
   Else
      mREPAIR_ORDER_ID = ""
   End If
   
   SelectP405 = True

BEFORE_EXIT:
   Unload frmEMSS422s
   Exit Function
ErrHandle:
   Unload frmEMSS422s
   Call gErrhandler.LogError(MODULE_NAME, "SelectP405")
   err.Raise gErrhandler.LastErrNo, "SelectP405", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   If Not mFlagFormLoadComplete Then
      Me.Enabled = True
      If txtDoc_no.Enabled Then
         txtDoc_no.SetFocus
      End If
      mFlagFormLoadComplete = True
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

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearAllData
   mFlagOverHaul = False
   MainMode = Add
   
   Call SetMainMode(MainMode)
   Call SetMode(Me, Add)
   Call SetOrderMode
   Call SetDescMode
   Call SetEnableTab(False)
   Call SetBCheck(False)
   Call SetModeForJob
   Call SetChkOverHaul
   
   cmdSave3.Caption = "แก้ไข"
   cmdSave3.Enabled = False
   cmdCloseProcument.Caption = "ปิดใบเบิก"
   
   Call GetMainData(2)
   
   mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   If MainMode = Edit Then
      txtDoc_no.Text = mDOC_NO
      If GetMainData(1) Then
         MainMode = Ready
         StatusMode = Ready
      Else
         MainMode = Initial
         mBlnCanCloseProcument = False
      End If
   Else
      Call ClearAllData
      MainMode = Initial
      txtDoc_no.Text = ""
   End If
   
   Call SetStatusMode
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call FillDataGrdData1
   Call FillDataGrdData2
   Call FillDataGrdData4
   Call SetCheckStatus
   Call SetBCheck(False)
   
   Call SetChkOverHaul
   Call SetCmdCloseProcument(True)
   
   If OrderMode = Add Then
      cmdEdit_part.Caption = "แก้ไขรายการ"
      cmdDel_part.Caption = "ลบรายการ"
   End If
   Call SetOrderMode
   OrderMode = Initial
   
   If DescMode = Add Then
      cmdEdit_desc.Caption = "แก้ไขรายการ"
      cmdDel_desc.Caption = "ลบรายการ"
   End If
   Call SetDescMode
   DescMode = Initial
   
   '   cmdEq_Sysytem_Code.Enabled = False
   mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   MainMode = Edit
   Call SetMainMode(MainMode)
   Call SetMode(Me, MainMode)
   Call SetOrderMode
   Call SetDescMode
   Call SetEnableTab(False)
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Len(mP608_No) > 0 Then
      frmEMSS332.SetIsWarning = mWarning
      frmEMSS332.SetFromMenu = bFromMenu
      frmEMSS332.ServiceTableID = mServiceTableID
      frmEMSS332.GetDataOnload = True
      Call Openform_Child(frmEMSS332, , True)
'      Call frmEMSS332.GetServiceTable
'      Call frmEMSS332.RefreshMode
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload Me
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If SaveAllData Then
      txtDoc_no.Text = mDOC_NO
      If Not GetMainData(1) Then
         mBlnCanCloseProcument = False
         GoTo BEFORE_EXIT:
      End If
      
      mLock.UnlockUI
      
      MainMode = Ready
      StatusMode = Ready
      Call SetMainMode(MainMode)
      Call FillDataGrdData1
      Call FillDataGrdData2
      Call FillDataGrdData4
      Call SetButtonEvent
      Call SetStatusMode
      Call SetCheckStatus
      Call SetBCheck(False)
      
      Call SetCmdCloseProcument(True)
      
      If bDoc_status_purchase = True Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      End If
      
      If OrderMode = Add Then
         cmdEdit_part.Caption = "แก้ไขรายการ"
         cmdDel_part.Caption = "ลบรายการ"
      End If
      Call SetOrderMode
      OrderMode = Initial
      
      If DescMode = Add Then
         cmdEdit_desc.Caption = "แก้ไขรายการ"
         cmdDel_desc.Caption = "ลบรายการ"
      End If
      Call SetDescMode
      DescMode = Initial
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

Private Function SaveAllData() As Boolean
On Error GoTo ErrHandle

   SaveAllData = False
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not ChkDataInGrd1 Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not ChkDupInGrd Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not ChkDupInGrd2 Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not CheckStockBFIns Then
      GoTo BEFORE_EXIT
   End If
   
   If MainMode = Add Then
      If Not InsertData Then
         GoTo BEFORE_EXIT:
      End If
   ElseIf MainMode = Edit Then
      If Not UpdateData Then
         GoTo BEFORE_EXIT:
      End If
   End If

   SaveAllData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveAllData")
   err.Raise gErrhandler.LastErrNo, "SaveAllData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdDoc_no.tag = "SEARCH"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSave3.tag = "EDIT-STATUS"
   cmdCloseProcument.tag = "CLOSE_PROCUMENT"
   
   Call InitForm_Style(Me)
   
   Fra1.Height = 4820
   Fra1.Left = 0
   Fra1.Top = 1300
   Fra1.width = 11655
   
   fra2.Height = 4820
   fra2.Left = 0
   fra2.Top = 1300
   fra2.width = 11655
   
   fra3.Height = 4820
   fra3.Left = 0
   fra3.Top = 1300
   fra3.width = 11655
   
   fra4.Height = 4820
   fra4.Left = 0
   fra4.Top = 1300
   fra4.width = 11655
   
   '********* InitGrid ********
   Call InitGrdData1
   Call InitGrdData2
   Call InitGrdData3
   Call InitGrdData4
   
   Call InitMaskMachine(MskMachineID)
   
   '********* Set Mode ********
   MainMode = Initial
   StatusMode = Initial
   OrderMode = Initial
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call SetOrderMode
   cmdSave3.Enabled = False
   mBlnCanCloseProcument = False
   Call SetCmdCloseProcument
   
   cboRequestName.Clone = gCboOfficer
   cboRequestName.LockLevel = cbsOffice
   
   cboApproveName.Clone = gCboOfficer
   cboApproveName.LockLevel = cbsOffice
   
   cboReceiveName.Clone = gCboOfficer
   cboApproveName.LockLevel = cbsOffice
   
   '********* Set Mode2 ********
   If Len(mP608_No) > 0 Then
      If Len(mP104_No) > 0 Then
         txtDoc_no.Text = mP104_No
         MskMachineID.Text = mDOH_NO
         MainMode = Ready
         StatusMode = Ready
         Call SetMainMode(MainMode)
         Call SetMode(Me, MainMode)
         Call SetOrderMode
         If Not GetMainData(1) Then
            mBlnCanCloseProcument = False
            GoTo BEFORE_EXIT
         End If
         Call SetButtonEvent
         Call SetStatusMode
         Call FillDataGrdData1
         Call FillDataGrdData2
         Call FillDataGrdData4
         Call SetCheckStatus
         Call SetBCheck(False)
         
         Call SetCmdCloseProcument(True)
         
         If bDoc_status_purchase = True Then
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         End If
      Else
         MainMode = Add
         StatusMode = Initial
         Call SetMainMode(MainMode)
         Call SetMode(Me, MainMode)
         If mGetModelDetail Then
            If Not GetModelDetail Then
               GoTo BEFORE_EXIT
            End If
         End If
         txtP608.Text = mP608_No
         MskMachineID.Text = mDOH_NO
         If Not MySearchP608 Then
            GoTo BEFORE_EXIT:
         End If
         Call SetOrderMode
         Call SetDescMode
         Call SetEnableTab(False)
         Call SetBCheck(False)
         Call SetForFrm332
         cmdSave3.Caption = "แก้ไข"
         cmdCloseProcument.Caption = "ปิดใบเบิก"
         cmdSave3.Enabled = False
      End If
   End If
   
   SmartTab1.AddMenu ("รายการเบิกอะไหล่")
   SmartTab1.AddMenu ("รายการอะไหล่เทียบเท่า")
   SmartTab1.AddMenu ("รายการจ่าย")
   SmartTab1.AddMenu ("รายการคืน")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   lblApproveDate.Visible = False
   mskDate_approve.Visible = False
   cmdDate_approve.Visible = False
   
   lblReceiveDate.Visible = False
   mskDate_Receive.Visible = False
   cmdDate_Receive.Visible = False
   
   cmdDoc_date.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_Request.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_approve.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_Receive.Picture = LoadResPicture("CALENDAR", 0)
   
   If gFlagForJob = FLAG_FOR_JOB_LUBRICATE_FLAG Then
      optFor_job_L.value = True
      Frame6.Visible = False
      Frame7.Visible = True
   ElseIf gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG Then
      optFor_job_R.value = True
      Frame6.Visible = True
      Frame7.Visible = False
   ElseIf gFlagForJob = CONST_FLAG_FOR_REPAIR_S Then
      optFor_repair_S.value = True
      fraCaseStock.Visible = True
      OptStock_E7.value = True
   End If
   
   If mSystemCode = "E4" Then
      chkComponent.Visible = True
      chkComponent.value = 0
   Else
      chkComponent.Visible = False
      chkComponent.value = 0
   End If
   
   If mRequestName <> "" Then
      cboRequestName.Text = mRequestName
   End If
   If mRequestPosition <> "" Then
      txtRequest_position.Text = mRequestPosition
   End If
   If mApproveName <> "" Then
      cboApproveName.Text = mApproveName
   End If
   If mApprovePosition <> "" Then
      txtApprove_position.Text = mApprovePosition
   End If

   chkOvh.Visible = False
   chkOvh.value = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetModelDetail() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngModelType As Long
   Dim pData() As String 'P
   Dim lngE_Count As Long
   Dim lngT_Count As Long
   Dim lngP_Count As Long

   GetModelDetail = False
   
   strServiceName = "E3_GetModelDetail"

   mCArray1.Clear
   mCArray2.Clear
   mCArray3.Clear

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", mModelCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_CODE", mServiceCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", 1) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If

   ReDim pData(CONST_N_COL_COUNT - 1) As String

   lngP_Count = Val(gSASc.SASDGetValue(lngSout, "P_COUNT"))

   For i = 1 To lngP_Count

      lngRow = i - 1
      pData(CONST_N_PART_ORDER) = CStr(i)
      pData(CONST_N_EQ_SYSTEM_CODE) = ""
      pData(CONST_N_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE", lngRow)
      pData(CONST_N_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE", lngRow)
      pData(CONST_N_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", lngRow)
      pData(CONST_N_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE", lngRow)
      pData(CONST_N_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORTNAME", lngRow)
      pData(CONST_N_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "AMOUNT", lngRow)
      pData(CONST_N_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_ID", lngRow)
      pData(CONST_N_EQ_SYSTEM_ID) = ""
      pData(CONST_N_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME", lngRow)
      pData(CONST_N_PART_TYPE_NAME) = ""
      pData(CONST_N_EQ_SYSTEM_NAME) = ""

      If Not mCArray1.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx1.Rebind

   GetModelDetail = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetModelDetail")
   err.Raise gErrhandler.LastErrNo, "GetModelDetail", gErrhandler.LastErrMsg
End Function

Private Sub InitGrdData1()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx1 = New CGridEX
   Set mCArray1 = New CGrdArray

   Call Grid_Init_Default(grdData1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)

   m_TotalWidth = 23

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_N_COL_COUNT)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)

   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = True
   grdData1.AllowEdit = False
   grdData1.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData1")
   err.Raise gErrhandler.LastErrNo, "InitGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdData2()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CGrdArray

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชนิด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขอะไหล่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อื่นๆ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "check", 0, jgexAlignLeft, , , False)

   m_TotalWidth = 17

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_M_COL_COUNT)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = True
   grdData2.AllowEdit = False
   grdData2.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData2")
   err.Raise gErrhandler.LastErrNo, "InitGrdData2", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdData3()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx3 = New CGridEX
   Set mCArray3 = New CGrdArray

   Call Grid_Init_Default(grdData3, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขอะไหล่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสพัสดุ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายจากคลัง", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายโดยซื้อใหม่", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาหน่วยละ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้จ่าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 25

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth)
   Call mCArray3.init(CONST_P1_COL_COUNT)
   Call mCGridEx3.InitObject(grdData3, mCArray3, , False)

   mCGridEx3.AutoSortColumn = False
   mCGridEx3.NotColumnResize = True
   grdData3.AllowEdit = False
   '   grdData3.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData3")
   err.Raise gErrhandler.LastErrNo, "InitGrdData3", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrdData4()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx4 = New CGridEX
   Set mCArray4 = New CGrdArray

   Call Grid_Init_Default(grdData4, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขอะไหล่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสพัสดุ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายจากคลัง", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายโดยซื้อใหม่", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้จริง", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คืน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาหน่วยละ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้คืน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่คืน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 25

   Call CrateGrid(grdData4, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData4, m_GXColumns, m_TotalWidth)
   Call mCArray4.init(CONST_P2_COL_COUNT)
   Call mCGridEx4.InitObject(grdData4, mCArray4, , False)

   mCGridEx4.AutoSortColumn = False
   mCGridEx4.NotColumnResize = True
   grdData4.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData4")
   err.Raise gErrhandler.LastErrNo, "InitGrdData4", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call SmartTab1.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSS333 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDate_approve_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_approve)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_approve_GotFocus")
   err.Raise gErrhandler.LastErrNo, "mskDate_approve_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Receive_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_Receive)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Receive_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Request_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_Request)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Request_GotFocus")
   err.Raise gErrhandler.LastErrNo, "mskDate_Request_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskDoc_date_Change()
On Error GoTo ErrHandle

   If Not Validate_Date(mskDoc_date.Text, True, , "วันที่ใบเบิก", False) Then
      txtPeriod.Text = ""
      txtYear.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtPeriod.Text = GetPeriod(mskDoc_date.Text)
   txtYear.Text = GetBudgetYear(Trim$(mskDoc_date.Text))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoc_date_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoc_date_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDoc_date)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoc_date_GotFocus")
   err.Raise gErrhandler.LastErrNo, "mskDoc_date_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskDoc_date_LostFocus()
On Error GoTo ErrHandle

   If mskDoc_date.Text = gConstMskDate Then
      GoTo BEFORE_EXIT:
   Else
   
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoc_date_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optFor_repair_R_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If AlertChangeJob(CONST_FLAG_FOR_REPAIR_R) Then
      fraCaseStock.Visible = False
      Label1.Visible = True
      MskMachineID.Visible = True
      Frame11.Visible = True
      If optFor_job_L.value = True Then
         Frame6.Visible = False
         Frame7.Visible = True
      Else
         Frame6.Visible = True
         Frame7.Visible = False
      End If
      
      If grdData1.ItemCount > 0 Then
         txtEq_system_no.Locked = False
         cmdEq_system_id.Enabled = True
      Else
         If OrderMode <> Initial Then
            txtEq_system_no.Locked = False
            cmdEq_system_id.Enabled = True
         End If
      End If
      
      If gFlagForJob = FLAG_FOR_JOB_LUBRICATE_FLAG Then
         optFor_job_L.value = True
         txtP601.Text = ""
         txtP405.Text = ""
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
            MskMachineID.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            MskMachineID.Text = gConstMachineFormat8
         End If
         mREPAIR_ORDER_ID = ""
         Frame6.Visible = False
         Frame7.Visible = True
      ElseIf gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG Then
         optFor_job_R.value = True
         txtP608.Text = ""
         mP608Date = ""
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
            MskMachineID.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            MskMachineID.Text = gConstMachineFormat8
         End If
         mSERVICE_TABLE_ID = ""
         
         Frame6.Visible = True
         Frame7.Visible = False
         
      End If
   
      Call SetChkOverHaul
      
   End If
   '   Call AlertChangeJob(CONST_FLAG_FOR_REPAIR_R)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optFor_repair_R_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optFor_repair_S_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If AlertChangeJob(CONST_FLAG_FOR_REPAIR_S) Then
      txtP608.Text = ""
      mP608Date = ""
      txtP405.Text = ""
      txtP601.Text = ""
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         MskMachineID.Text = gConstMachineFormat9
      Else ' นอกเงินทุน
         MskMachineID.Text = gConstMachineFormat8
      End If
      mSERVICE_TABLE_ID = ""
      mREPAIR_ORDER_ID = ""
      
      Label1.Visible = False
      MskMachineID.Visible = False
      Frame6.Visible = False
      Frame7.Visible = False
      Frame11.Visible = False
      fraCaseStock.Visible = True
      
      txtEq_system_no.Locked = True
      cmdEq_system_id.Enabled = False
      If gFlagForJob = FLAG_FOR_JOB_LUBRICATE_FLAG Or gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG Then
         OptStock_Lubricate.value = True
      Else
         OptStock_E7.value = True
      End If
      
      Call SetChkOverHaul
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optFor_repair_S_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function AlertChangeJob(pData As String) As Boolean
On Error GoTo ErrHandle

   Dim MsgType As String
   Dim i As Long

   AlertChangeJob = True
   
   If grdData1.ItemCount > 0 Then   '******** ทำเมื่อมีข้อมูลในGrid แล้วเท่านั้น
      If pData = CONST_FLAG_FOR_REPAIR_R Then
         MsgType = CONST_FLAG_FOR_REPAIR_R_NAME
      Else
         MsgType = CONST_FLAG_FOR_REPAIR_S_NAME
      End If
      If MsgBox(GetMsg(Edit_Data_Confirm, MsgType), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
         If pData = CONST_FLAG_FOR_REPAIR_R Then
            optFor_repair_S.value = True
         Else
            optFor_repair_R.value = True
         End If
         AlertChangeJob = False
         GoTo BEFORE_EXIT
      End If
      
      '*********** เปลี่ยนข้อมูลภายในGrid ************
      If pData = CONST_FLAG_FOR_REPAIR_R Then   '****** เบิกเพื่อซ่อม
         For i = 1 To grdData1.ItemCount
            mCArray1.data(grdData1.RowIndex(i), CONST_N_EQ_SYSTEM_ID) = ""
            mCArray1.data(grdData1.RowIndex(i), CONST_N_EQ_SYSTEM_CODE) = ""
            mCArray1.data(grdData1.RowIndex(i), CONST_N_EQ_SYSTEM_NAME) = ""
         Next i
      Else     '******* เบิกเพื่อ stock
         For i = 1 To grdData1.ItemCount
            mCArray1.data(grdData1.RowIndex(i), CONST_N_EQ_SYSTEM_ID) = CONST_FREESYMBOL_ID
            mCArray1.data(grdData1.RowIndex(i), CONST_N_EQ_SYSTEM_CODE) = CONST_FREESYMBOL
            mCArray1.data(grdData1.RowIndex(i), CONST_N_EQ_SYSTEM_NAME) = CONST_FREESYMBOL_NAME
         Next
      End If
      
      mCGridEx1.Rebind
      Call FillDataGrdData1
   Else
      Call SetEQ_System
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AlertChangeJob")
   err.Raise gErrhandler.LastErrNo, "AlertChangeJob", gErrhandler.LastErrMsg
End Function

Private Sub SetEQ_System()
On Error GoTo ErrHandle

   txtPart_order.Text = CStr(grdData1.ItemCount + 1)
   If optFor_repair_R.value = True Then
      mEq_system_id = ""
      txtEq_system_no.Text = ""
      txtEq_system_name.Text = ""
   Else
      If OrderMode = Initial Then
         mEq_system_id = ""
         txtEq_system_no.Text = ""
         txtEq_system_name.Text = ""
      Else
         mEq_system_id = CONST_FREESYMBOL_ID
         txtEq_system_no.Text = CONST_FREESYMBOL
         txtEq_system_name.Text = CONST_FREESYMBOL_NAME
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEQ_System")
   err.Raise gErrhandler.LastErrNo, "SetEQ_System", gErrhandler.LastErrMsg
End Sub

Private Sub optFor_job_R_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtP608.Text = ""
   mP608Date = ""
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      MskMachineID.Text = gConstMachineFormat8
   End If
   mSERVICE_TABLE_ID = ""
   
   Frame6.Visible = True
   Frame7.Visible = False
   'fraCaseStock.Visible = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optFor_job_R_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optFor_job_L_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   txtP601.Text = ""
   txtP405.Text = ""
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      MskMachineID.Text = gConstMachineFormat8
   End If
   mREPAIR_ORDER_ID = ""
   Frame6.Visible = False
   Frame7.Visible = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optFor_job_L_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetChkOverHaul()
On Error GoTo ErrHandle
      
   If gFlagForJob = FLAG_FOR_JOB_LUBRICATE_FLAG Then
      If chkOvh.Visible Then chkOvh.Visible = False
      chkOvh.value = Unchecked
   ElseIf gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG Then
      If optFor_repair_S.value Then
         If OptStock_Lubricate.value Then
            If Not chkOvh.Visible Then chkOvh.Visible = True
            chkOvh.value = IIf(mFlagOverHaul, checked, Unchecked)
         Else
            If chkOvh.Visible Then chkOvh.Visible = False
            chkOvh.value = Unchecked
         End If
      Else
         If chkOvh.Visible Then chkOvh.Visible = False
         chkOvh.value = Unchecked
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setChkOverHaul")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptStock_E7_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   SetChkOverHaul
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptStock_Lubricate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptStock_Lubricate_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
    
   SetChkOverHaul

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptStock_Lubricate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(Index As Integer)
On Error GoTo ErrHandle

   If Index = 0 Then
      If MainMode = Ready Then
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
      ElseIf MainMode <> Initial Then
         cmdSave.Visible = True
         cmdCancel.Visible = True
      End If
      Fra1.Visible = True
      fra2.Visible = False
      fra3.Visible = False
      fra4.Visible = False
   ElseIf Index = 1 Then
      If MainMode = Ready Then
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
      ElseIf MainMode <> Initial Then
         cmdSave.Visible = True
         cmdCancel.Visible = True
      End If
      Fra1.Visible = False
      fra2.Visible = True
      fra3.Visible = False
      fra4.Visible = False
   ElseIf Index = 2 Then
      If MainMode = Ready Then
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
      Else
         cmdSave.Visible = False
         cmdCancel.Visible = False
      End If
      Fra1.Visible = False
      fra2.Visible = False
      fra3.Visible = True
      fra4.Visible = False
   ElseIf Index = 3 Then
      If MainMode = Ready Then
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
      Else
         cmdSave.Visible = False
         cmdCancel.Visible = False
      End If
      Fra1.Visible = False
      fra2.Visible = False
      fra3.Visible = False
      fra4.Visible = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetMainMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim UI As control

   Select Case Mode
      Case Enum_ScrMode.Initial
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False: cmdSearch.Enabled = False
         cmdPrint.Enabled = False
         cmdAdd.Visible = True: cmdEdit.Visible = False
         cmdDelete.Visible = False: cmdSearch.Visible = True
         cmdPrint.Visible = False: cmdSave.Visible = False
         cmdCancel.Visible = False: cmdExit.Visible = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDoc_no.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
               Else
                  UI.Locked = False
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               If UI.name = MskMachineID.name Then
                  UI.Enabled = False
                  UI.TabStop = False
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     MskMachineID.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     MskMachineID.Text = gConstMachineFormat8
                  End If
               Else
                  UI.Enabled = False
                  UI.TabStop = False
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is GridEX Then
               UI.Enabled = False
               UI.TabStop = False
            ElseIf TypeOf UI Is ComboBox Then
               UI.Locked = True
               UI.TabStop = False
               UI.Text = ""
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = False
               UI.Locked = True
               UI.TabStop = False
               UI.Text = ""
               UI.listindex = -1
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = False
               UI.TabStop = False
               UI.value = 0
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = False
               UI.TabStop = False
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdExit.name Or _
                  UI.name = cmdSearch.name Or UI.name = cmdDoc_no.name Then
                  UI.Enabled = cBoolTag(UI.tag)
               Else
                  UI.Enabled = False
               End If
            End If
         Next
      
         lblStatus.Caption = ""
         mCArray1.Clear
         mCGridEx1.DataClear
         mCGridEx1.Rebind
      
         mCArray2.Clear
         mCGridEx2.DataClear
         mCGridEx2.Rebind
      
         mCArray3.Clear
         mCGridEx3.DataClear
         mCGridEx3.Rebind
      
         mCArray4.Clear
         mCGridEx4.DataClear
         mCGridEx4.Rebind
      
         SmartTab1.Selected(0) = True
      Case Enum_ScrMode.Add
         cmdAdd.Enabled = False: cmdEdit.Enabled = False
         cmdDelete.Enabled = False: cmdSearch.Enabled = False
         cmdPrint.Enabled = False
         cmdAdd.Visible = True: cmdEdit.Visible = False
         cmdDelete.Visible = False: cmdSearch.Visible = True
         cmdPrint.Visible = False: cmdSave.Visible = False
         cmdCancel.Visible = False: cmdExit.Visible = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               UI.Locked = False
               UI.TabStop = True
               UI.Text = ""
            ElseIf TypeOf UI Is MaskEdBox Then
               If UI.name = MskMachineID.name Then
                  UI.Enabled = False
                  UI.TabStop = False
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     MskMachineID.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     MskMachineID.Text = gConstMachineFormat8
                  End If
               Else
                  UI.Enabled = True
                  UI.TabStop = True
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is GridEX Then
               UI.Enabled = False
               UI.TabStop = False
            ElseIf TypeOf UI Is ComboBox Then
               UI.Locked = False
               UI.TabStop = True
               UI.listindex = -1
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
               UI.Locked = False
               UI.TabStop = True
               UI.Text = ""
               UI.listindex = -1
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = True
               UI.TabStop = True
               UI.value = 0
               If UI.name = "chkComponent" Then
                  If mSystemCode = "E4" Then
                     UI.Enabled = True
                  Else
                     UI.Enabled = False
                  End If
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = True
               UI.TabStop = True
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Then
                  UI.Enabled = False
               ElseIf UI.name = "cmdDoc_no" Then
                  UI.Enabled = False
               Else
                  UI.Enabled = cBoolTag(UI.tag)
               End If
            End If
         Next
         lblStatus.Caption = ""
         mCArray1.Clear
         mCGridEx1.DataClear
         mCGridEx1.Rebind
      
         mCArray2.Clear
         mCGridEx2.DataClear
         mCGridEx2.Rebind
      
         mCArray3.Clear
         mCGridEx3.DataClear
         mCGridEx3.Rebind
      
         mCArray4.Clear
         mCGridEx4.DataClear
         mCGridEx4.Rebind
      
      Case Enum_ScrMode.Edit
         cmdAdd.Enabled = False: cmdEdit.Enabled = False
         cmdDelete.Enabled = False: cmdSearch.Enabled = False
         cmdPrint.Enabled = False
         cmdAdd.Visible = False: cmdEdit.Visible = True
         cmdDelete.Visible = False: cmdSearch.Visible = True
         cmdPrint.Visible = False: cmdSave.Visible = False
         cmdCancel.Visible = False: cmdExit.Visible = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtP405.name Then
                  UI.Locked = True
                  UI.TabStop = False
               ElseIf UI.name = txtP601.name Then
                  UI.Locked = True
                  UI.TabStop = False
               ElseIf UI.name = txtP608.name Then
                  UI.Enabled = False
                  UI.TabStop = False
               Else
                  UI.Locked = False
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               If UI.name = MskMachineID.name Then
                  UI.Enabled = False
                  UI.TabStop = False
               Else
                  UI.Enabled = True
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is GridEX Then
               UI.Enabled = True
               UI.TabStop = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.Locked = False
               UI.TabStop = True
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
               UI.Locked = False
               UI.TabStop = True
            ElseIf TypeOf UI Is CheckBox Then
               If UI.name = "chkOvh" Then
                  If CBool(chkApprove.value) Then
                     UI.Enabled = False
                  Else
                     UI.Enabled = True
                  End If
                  UI.TabStop = True
               Else
                  UI.Enabled = True
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = False
               UI.TabStop = False
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdEdit.name Then
                  UI.Enabled = False
               ElseIf UI.name = "cmdDoc_no" Then
                  UI.Enabled = False
               ElseIf UI.name = "cmdP405" Then
                  UI.Enabled = False
               ElseIf UI.name = "cmdP608" Then
                  UI.Enabled = False
               Else
                  UI.Enabled = cBoolTag(UI.tag)
               End If
            End If
         Next
         Call SetEditFlagSameOrg
      Case Enum_ScrMode.Ready
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDoc_no.name Then
                  UI.Locked = True
                  UI.TabStop = False
               Else
                  UI.Locked = False
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = False
               UI.TabStop = False
            ElseIf TypeOf UI Is GridEX Then
               UI.Enabled = True
               UI.TabStop = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.Locked = True
               UI.TabStop = False
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
               UI.Locked = True
               UI.TabStop = False
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = False
               UI.TabStop = False
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = False
               UI.TabStop = False
            ElseIf TypeOf UI Is CommandButton Then
               UI.Enabled = False
            End If
         Next

         Me.Enabled = True
         cmdDoc_no.Enabled = cBoolTag(cmdDoc_no.tag)
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         cmdExit.Enabled = True
         cmdAdd.Visible = True: cmdEdit.Visible = True
         cmdDelete.Visible = True: cmdSearch.Visible = True
         cmdPrint.Visible = True: cmdSave.Visible = False
         cmdCancel.Visible = False: cmdExit.Visible = True
         txtP608.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMainMode")
   err.Raise gErrhandler.LastErrNo, "SetMainMode", gErrhandler.LastErrMsg
End Sub

Private Function SetOrderMode() As Boolean
On Error GoTo ErrHandle

   Dim bdata As Boolean

   If MainMode = Initial Or MainMode = Ready Then
      bdata = False
      cmdCopy_part.Enabled = False
      cmdAdd_part.Enabled = False
      cmdEdit_part.Enabled = False
      cmdDel_part.Enabled = False
      Call SetBrowser(False)
      Call SetTextOrder(bdata)
   Else
      cmdCopy_part.Enabled = True
      cmdAdd_part.Enabled = True
      Call SetBrowser(True)
      
      If grdData1.ItemCount > 0 Then
         grdData1.Enabled = True
         grdData1.TabStop = True
         bdata = True
         cmdEdit_part.Enabled = True
         cmdDel_part.Enabled = True
         Call SetTextOrder(bdata)
      Else
         grdData1.Enabled = False
         grdData1.TabStop = False
         bdata = False
         cmdEdit_part.Enabled = False
         cmdDel_part.Enabled = False
         Call SetTextOrder(bdata)
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOrderMode")
   err.Raise gErrhandler.LastErrNo, "SetOrderMode", gErrhandler.LastErrMsg
End Function

Private Sub SetBrowser(pData As Boolean)
On Error GoTo ErrHandle

   If pData = True Then
      If grdData1.ItemCount > 0 Then
         cmdEq_system_id.Enabled = True
         cmdMake.Enabled = True
         cmdMachineBrandID.Enabled = True
      Else
         cmdEq_system_id.Enabled = False
         cmdMake.Enabled = False
         cmdMachineBrandID.Enabled = False
      End If
   Else
      cmdEq_system_id.Enabled = False
      cmdMake.Enabled = False
      cmdMachineBrandID.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetBrowser")
   err.Raise gErrhandler.LastErrNo, "SetBrowser", gErrhandler.LastErrMsg
End Sub

Private Function SetDescMode() As Boolean
On Error GoTo ErrHandle

   Dim bdata As Boolean

   If MainMode = Initial Or MainMode = Ready Then
      bdata = False
      cmdAdd_desc.Enabled = False
      cmdEdit_desc.Enabled = False
      cmdDel_desc.Enabled = False
      Call SetTextDesc(bdata)
   Else
      cmdAdd_desc.Enabled = True

      If grdData2.ItemCount > 0 Then
         grdData2.Enabled = True
         grdData2.TabStop = True
         bdata = True
         cmdEdit_desc.Enabled = True
         cmdDel_desc.Enabled = True
         Call SetTextDesc(bdata)
      Else
         grdData2.Enabled = False
         grdData2.TabStop = False
         bdata = False
         cmdEdit_desc.Enabled = False
         cmdDel_desc.Enabled = False
         Call SetTextDesc(bdata)
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDescMode")
   err.Raise gErrhandler.LastErrNo, "SetDescMode", gErrhandler.LastErrMsg
End Function

Private Sub SetTextOrder(bdata As Boolean)
On Error GoTo ErrHandle

   If bdata = False Then
      cmdEq_system_id.Enabled = False
      cmdMake.Enabled = False
      cmdMachineBrandID.Enabled = False
      txtPart_order.Locked = True
      txtQuantity.Locked = True
      txtMake_code.Locked = True
      txtPart_code.Locked = True
      txtEq_system_no.Locked = True
   Else
      cmdMake.Enabled = True
      cmdMachineBrandID.Enabled = True
      txtPart_order.Locked = False
      txtQuantity.Locked = False
      txtMake_code.Locked = False
      txtPart_code.Locked = False
      If optFor_repair_S.value = True Then
         txtEq_system_no.Locked = True
         cmdEq_system_id.Enabled = False
      Else
         txtEq_system_no.Locked = False
         cmdEq_system_id.Enabled = True
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextOrder")
   err.Raise gErrhandler.LastErrNo, "SetTextOrder", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDataOrder_Detail()
On Error GoTo ErrHandle

   txtPart_code.Text = ""
   mPart_ID = ""
   txtQuantity.Text = ""
   txtEq_system_no.Text = ""
   txtEq_system_name.Text = ""
   txtPart_name.Text = ""
   txtPart_order.Text = ""
   txtMake_code.Text = ""
   txtMake_name.Text = ""
   txtPart_type_code.Text = ""
   txtPart_type_name.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataOrder_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearDataOrder_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddDataOrder()
On Error GoTo ErrHandle

   cmdCopy_part.Enabled = False
   cmdAdd_part.Enabled = False
   cmdEdit_part.Enabled = True
   cmdDel_part.Enabled = True
   cmdEdit_part.Caption = "บันทึกรายการ"
   cmdDel_part.Caption = "ยกเลิกรายการ"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataOrder")
   err.Raise gErrhandler.LastErrNo, "Case_AddDataOrder", gErrhandler.LastErrMsg
End Sub

Private Sub grdData1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillDataGrdData1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grddata1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDataGrdData1()
On Error GoTo ErrHandle

   If grdData1.row <= 0 Then
      txtPart_order.Text = ""
      txtMake_code.Text = ""
      txtPart_code.Text = ""
      mPart_ID = ""
      txtPart_name.Text = ""
      txtPart_type_code.Text = ""
      txtQuantity.Text = ""
      txtPart_type_name.Text = ""
      txtMake_name.Text = ""
      txtEq_system_no.Text = ""
      txtEq_system_name.Text = ""
      mEq_system_id = ""
      GoTo BEFORE_EXIT
   End If
    
   txtPart_order.Text = Trim$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ORDER))
   txtMake_code.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_MAKE_CODE)
   txtPart_code.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_CODE)
   txtPart_name.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_NAME)
   txtPart_type_code.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_TYPE_CODE)
   txtQuantity.Text = Format$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_QUANTITY), "0")
   mPart_ID = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ID)
   txtPart_type_name.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_TYPE_NAME)
   txtMake_name.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_MAKE_NAME)
   txtEq_system_no.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_CODE)
   txtEq_system_name.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_NAME)
   mEq_system_id = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_ID)
   mUnit_short_name = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_UNIT_SHORT_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData1")
   err.Raise gErrhandler.LastErrNo, "FillDataGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub grdData2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillDataGrdData2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grddata2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDataGrdData2()
On Error GoTo ErrHandle

   If grdData2.row <= 0 Then
      txtDesc_part_order.Text = ""
      txtDesc_species.Text = ""
      txtDesc_type.Text = ""
      txtdesc_model.Text = ""
      txtDesc_part_no.Text = ""
      txtDesc_other.Text = ""
      GoTo BEFORE_EXIT
   End If

   txtDesc_part_order.Text = Trim$(mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_PART_ORDER))
   txtDesc_species.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_SPECIES)
   txtDesc_type.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_TYPE)
   txtdesc_model.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_MODEL)
   txtDesc_part_no.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_PART_NO)
   txtDesc_other.Text = mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_OTHER)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData2")
   err.Raise gErrhandler.LastErrNo, "FillDataGrdData2", gErrhandler.LastErrMsg
End Sub

Private Sub grdData4_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillDataGrdData4

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grddata4_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDataGrdData4()
On Error GoTo ErrHandle

   If grdData4.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   txtReturn_part_code.Text = Trim$(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_TMP_PART_CODE))
   txtReturn_part_name.Text = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_TMP_PART_NAME)
   If mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_QUANTITY_STOCK) <> 0 Then
      txtGet_quantity.Text = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_QUANTITY_STOCK)
   Else
      txtGet_quantity.Text = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_QUANTITY_NEW)
   End If
   txtReturn_quantity.Text = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_RETURN_QUANTITY)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData4")
   err.Raise gErrhandler.LastErrNo, "FillDataGrdData4", gErrhandler.LastErrMsg
End Sub

Private Sub txtDoc_No_Change()
On Error GoTo ErrHandle

   Dim temp As String
   
   If MainMode = Ready Then
      mFlagOverHaul = False
      MainMode = Initial
      OrderMode = Initial
      DescMode = Initial
      StatusMode = Initial
      Call SetMainMode(MainMode)
      Call SetMode(Me, MainMode)
      Call SetOrderMode
      Call SetDescMode
      Call SetChkOverHaul
   End If
   mLock.UnlockUI

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim errcode As Long

   If KeyCode = vbKeyReturn Then
   
      If Not CheckKeyDown_Permission(cmdDoc_no.tag, KeyCode) Then
         GoTo BEFORE_EXIT
      End If
   
      If MainMode = Initial Or MainMode = Ready Then
         If Len(Trim$(txtDoc_no.Text)) = 0 Then
            'SendKeys "{TAB}"
         Else
            Call ClearAllData
            mDOC_NO = Trim$(txtDoc_no.Text)
            If Not GetMainData(1) Then
               mBlnCanCloseProcument = False
               GoTo BEFORE_EXIT
            End If
            
            mLock.UnlockUI
            MainMode = Ready
            StatusMode = Ready
            Call SetMode(Me, MainMode)
            Call SetMainMode(MainMode)
            Call SetOrderMode
            Call SetDescMode
            Call SetButtonEvent
            Call SetStatusMode
            Call FillDataGrdData1
            Call FillDataGrdData2
            Call FillDataGrdData4
            Call SetCheckStatus
            Call SetBCheck(False)
            Call SetChkOverHaul
            Call SetCmdCloseProcument(True)
               
            If bDoc_status_purchase = True Then
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
            End If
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_system_no_Change()
On Error GoTo ErrHandle

   mEq_system_id = ""
   txtEq_system_name.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_system_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function GetEq_System() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   GetEq_System = False
   
   strServiceName = "E4_GetEquipSystem"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtEq_system_no.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtEq_system_no.Text)) Then
         GoTo BEFORE_EXIT
      End If
   Else
      MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEq_system_no.Enabled Then
         txtEq_system_no.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "รหัสระบบ") Then
      GoTo BEFORE_EXIT
   End If

   If gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_LEVEL") = CONST_EQ_SYSTEM_LEVEL_MAIN Then
      MsgBox GetMsg(No_Data_Match, "รหัสระบบ", "ต้องเป็นรหัสระบบหลัก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEq_system_no.Enabled Then
         txtEq_system_no.SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      mEq_system_id = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_ID")
      txtEq_system_name.Text = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_NAME")
   End If
   
   GetEq_System = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEq_System")
   err.Raise gErrhandler.LastErrNo, "GetEq_System", gErrhandler.LastErrMsg
End Function

Private Sub txtEq_system_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii = vbKeyReturn Then
      
      If Not GetEq_System Then
         GoTo BEFORE_EXIT
      End If
      
      Me.Enabled = True
      If txtEq_system_no.Enabled Then
         Call SetHighLightTextBox(txtEq_system_no)
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_system_no_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_code_Change()
On Error GoTo ErrHandle
   
   If Not mFlagProcessByUser Or Not mFlagMakeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   mMake_ID = ""
   txtMake_name.Text = ""
   txtPart_code.Text = ""
   mPart_ID = ""
   txtPart_name.Text = ""
   mFlagMakeCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetMake_Name() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim sData As String
   Dim strServiceName As String
   Dim blnFlagOverLimitRows As Boolean
   Dim blnEOF As Boolean
   Dim RowCount As Long
   Dim i As Long
   
   Dim pData2() As String
   
   Dim out_MAKE_NAME As String
   Dim out_MAKE_ID As String
   
   Dim lng_MAKE_NAME As Long
   Dim lng_MAKE_ID As Long

   GetMake_Name = False
   
   strServiceName = "E6_GetMake"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtMake_code.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", Trim$(txtMake_code.Text)) Then GoTo BEFORE_EXIT
   Else
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMake_code.Enabled Then
         txtMake_code.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "ยี่ห้อ") Then
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   RowCount = Val(sData)
   
   mMake_ID = SASDGetValue_Array(gSASc, lngSout, "MAKE_ID", 0)
   txtMake_name.Text = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME", 0)
   
   mFlagMakeCodeOK = True
   
   GetMake_Name = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMake_Name")
   err.Raise gErrhandler.LastErrNo, "GetMake_Name", gErrhandler.LastErrMsg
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

   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_ID", mPart_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   intCount = Val(gSASc.SASDGetValue(lngSout, "CNT"))
   strStatus = SASDGetValue(gSASc, lngSout, "STATUS")
   If strStatus = "N" Then
      MsgBox ("หมายเลขพัสดุ " & txtPart_code.Text & " มีสถานะเป็นยกเลิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   ElseIf intCount = 0 Then
      If MsgBox("หมายเลขพัสดุ " & txtPart_code.Text & " ยังไม่ลงทะเบียน  ต้องการลงทะเบียนพัสดุหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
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
   err.Raise gErrhandler.LastErrNo, "GetPartInvtory", gErrhandler.LastErrMsg
End Function

Private Function GetPartInvtory2() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strServiceName As String
   Dim intCount As Integer

   GetPartInvtory2 = False
   
   strServiceName = "E3_GetPartInvtory2"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Trim$(mPart_ID) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_ID", Trim$(mPart_ID)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", txtPart_code.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", mMake_ID) Or mMake_ID = "" Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FUEL", "N") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, False) Then GoTo BEFORE_EXIT
   
   txtPart_code.Text = gSASc.SASDGetValue(lngSout, "PART_CODE")
   mPart_ID = gSASc.SASDGetValue(lngSout, "PART_ID")
   txtPart_name.Text = gSASc.SASDGetValue(lngSout, "PART_NAME")
   
   GetPartInvtory2 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPartInvtory")
   err.Raise gErrhandler.LastErrNo, "GetPartInvtory", gErrhandler.LastErrMsg
End Function

Private Sub txtMake_code_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not GetMake_Name Then GoTo BEFORE_EXIT
   
   Me.Enabled = True
   If txtMake_code.Enabled Then
      Call SetHighLightTextBox(txtMake_code)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_Change()
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      MskMachineID.Text = gConstMachineFormat8
   End If
   txtP601.Text = ""
   mREPAIR_ORDER_ID = ""
   mP405StartDate = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   Dim temp As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtP405.Text)) > 0 Then
         If Not MySearchP405 Then
            txtP405.Text = ""
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySearchP405() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim strPartReqCnt As String
   Dim orderStatus As String
   Dim cls As clsPipeData
   
   MySearchP405 = False
   
   strServiceName = "E4_SrhRepairOrder"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO_LIKE", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO", Trim$(txtP405.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "อ้างถึงพ.4-05") Then GoTo BEFORE_EXIT
   
   lngRowCount = Val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = Val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   If lngRowCount <= 0 Then
      GoTo BEFORE_EXIT:
   End If
   
   Set cls = New clsPipeData
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, lngColCount, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(0, "REPAIR_ORDER_DOC_STATUS")
      Call .SetValue(1, "REPAIR_REQ_DOC_NO")
      Call .SetValue(2, "REPAIR_ORDER_DOC_NO")
      Call .SetValue(3, "DOH_NO")
      Call .SetValue(4, "REPAIR_ORDER_ID")
      Call .SetValue(5, "DOH_ID")
      Call .SetValue(6, "REPAIR_ORDER_START_DATE")
      Call .SetValue(7, "PART_REQ_CNT")
   
      For i = 1 To lngRowCount
   
         lngRow = i - 1
         orderStatus = .GetValue(0)
         
         If orderStatus = gReqStatus.Open Then
            strPartReqCnt = .GetValue(7)
            If Val(strPartReqCnt) > 0 Then
               If MsgBox("มีข้อมูลการเบิกอะไหล่ของใบสั่งงานนี้แล้ว ต้องการทำต่อหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
                  GoTo BEFORE_EXIT
               End If
            End If
            
            txtP601.Text = .GetValue(1)
            txtP405.Text = .GetValue(2)
            MskMachineID.Text = Format_Machine(.GetValue(3))
            mREPAIR_ORDER_ID = .GetValue(4)
            mDOH_ID = .GetValue(5)
            mP405StartDate = .GetValue(6)
            mP405StartDate = SmartIIf(Len(mP405StartDate) = 0, "", ThaiDate(mP405StartDate))
         Else
            MsgBox GetMsg(Load_Data_Fail, "ใบสั่งบริการปิดแล้ว"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT:
         End If
      Next i
   
   End With

   MySearchP405 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchP405")
   err.Raise gErrhandler.LastErrNo, "MySearchP405", gErrhandler.LastErrMsg
End Function

Private Sub txtP608_Change()
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      MskMachineID.Text = gConstMachineFormat8
   End If
   mSERVICE_TABLE_ID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP608_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP608_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtP608.Text)) > 0 Then
         If Not MySearchP608 Then
            txtP608.Text = ""
            mP608Date = ""
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               MskMachineID.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               MskMachineID.Text = gConstMachineFormat8
            End If
            mSERVICE_TABLE_ID = ""
            GoTo BEFORE_EXIT:
         End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP608_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySearchP608() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim strT As String
   Dim strD As String
   Dim ServiceStatus As String
   Dim strDohNo As String
   Dim strPartReqCnt As String
   
   MySearchP608 = False
   
   strServiceName = "E3_SrhServiceTable"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO", Trim$(txtP608.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO_LIKE", "N") Then GoTo BEFORE_EXIT
   
   strDohNo = MskMachineID.Text
   If Len(strDohNo) > 0 Then
      strDohNo = Format_Machine(strDohNo, False)
   Else
      strDohNo = ""
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strDohNo) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "อ้างถึงพ.6-08") Then GoTo BEFORE_EXIT
   
   ServiceStatus = Replace(SASDGetValue(gSASc, lngSout, "DOC_STATUS"), "|", "")
   
   If ServiceStatus = gReqStatus.Open Then
      strPartReqCnt = Replace(SASDGetValue(gSASc, lngSout, "PART_REQ_CNT"), "|", "")
      If Val(strPartReqCnt) > 0 Then
         If MsgBox("มีข้อมูลการเบิกอะไหล่ของใบสั่งบริการนี้แล้ว ต้องการทำต่อหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      txtP608.Text = Replace(SASDGetValue(gSASc, lngSout, "P608_NO"), "|", "")
      mP608Date = ThaiDate(Replace(SASDGetValue(gSASc, lngSout, "DOC_DATE"), "|", ""), True)
      MskMachineID.Text = Format_Machine(Replace(SASDGetValue(gSASc, lngSout, "DOH_NO"), "|", ""))
      mSERVICE_TABLE_ID = Replace(SASDGetValue(gSASc, lngSout, "SERVICE_TABLE_ID"), "|", "")
      mDOH_ID = Replace(SASDGetValue(gSASc, lngSout, "DOH_ID"), "|", "")
   Else
      MsgBox GetMsg(Load_Data_Fail, "ใบสั่งบริการปิดแล้ว"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT:
   End If
      
   MySearchP608 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchP608")
   err.Raise gErrhandler.LastErrNo, "MySearchP608", gErrhandler.LastErrMsg
End Function

Private Sub txtPart_code_Change()
On Error GoTo ErrHandle
   
   If Not mFlagProcessByUser Or Not mFlagPartCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   mPart_ID = ""
   txtPart_name.Text = ""
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetPart_Name(Optional ByVal PartStatusCheck As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim sData As String
   Dim sMsgThai As String
   Dim strServiceName As String

   GetPart_Name = False
   
   strServiceName = "E8_GetPart"
   
   blnGetPartInvtory2 = False
   
   If Len(mMake_ID) = 0 Then
      If Len(txtMake_code.Text) > 0 Then
         If Not GetMake_Name Then
            GoTo BEFORE_EXIT
         End If
      Else
         MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtMake_code.Enabled Then
            txtMake_code.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
   End If
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If (PartStatusCheck) Then
      If Not SASDAddVar(gSASc, lngSin, "PART_STATUS_CHECK", "Y") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", mMake_ID) Then GoTo BEFORE_EXIT
   If Trim$(mPart_ID) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_ID", Trim$(mPart_ID)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", txtPart_code.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", "2548") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If chkComponent.value = 1 Then
      If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_CODE", "09") Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FUEL", "N") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then
      GoTo BEFORE_EXIT
   End If

   If lngSout <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , strServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(lngSout, "RET_CODE")
   
   If Val(sData) = RET_DATA_NOT_FOUND Then
      txtPart_name.Text = ""
      blnGetPartInvtory2 = True
      GoTo BEFORE_EXIT
   ElseIf Val(sData) = RET_INVALID_PRECONDITION Or Val(sData) = RET_DUPLICATE_DATA Then
      sMsgThai = gSASc.SASDGetValue(lngSout, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Invalid_Data, , " " & sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(lngSout, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   mFlagPartCodeOK = True
   
   txtPart_code.Text = SASDGetValue(gSASc, lngSout, "PART_CODE")
   mPart_ID = SASDGetValue(gSASc, lngSout, "PART_ID")
   txtPart_name.Text = SASDGetValue(gSASc, lngSout, "PART_NAME")
   txtPart_type_code.Text = SASDGetValue(gSASc, lngSout, "PART_TYPE_CODE")
   txtPart_type_name.Text = SASDGetValue(gSASc, lngSout, "PART_TYPE_NAME")
   mUnit_short_name = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   
   mFlagPartCodeOK = True
   
   GetPart_Name = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPart_Name")
   err.Raise gErrhandler.LastErrNo, "GetPart_Name", gErrhandler.LastErrMsg
End Function

Private Sub Change_Order_Grid_Compare(ByVal iOrderOld As String, ByVal iOrderChange As String)
On Error GoTo ErrHandle

   Dim iRow As Long
   Dim i As Long

   For i = 1 To mCArray2.ItemCount
      If Val(mCArray2.data(i, CONST_M_PART_ORDER)) = Val(iOrderOld) Then
         If Val(mCArray2.data(i, CONST_M_DESC_CHECK)) = 0 Then
            mCArray2.data(i, CONST_M_PART_ORDER) = iOrderChange
            mCArray2.data(i, CONST_M_DESC_CHECK) = 1
         End If
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_Order_Grid_Compare")
   err.Raise gErrhandler.LastErrNo, "Change_Order_Grid_Compare", gErrhandler.LastErrMsg
End Sub

Private Sub InsertFirstOrder(ByVal blnAdd As Boolean, ByVal sNewOrder As String)
On Error GoTo ErrHandle

   Dim i As Long
   Dim sOrderOld As String, sOrderChange As String
   '############### แทรกลำดับที่1
   If blnAdd Then
      For i = 1 To mCArray1.ItemCount
         If Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) >= Val(sNewOrder) Then
            If Not (Not blnAdd And Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) = mCArray1.ItemCount) Then
               'เฉพาะ case แก้ไขที่ลำดับที่เป็นลำดับสุดท้ายไม่ทำ
               '#### มากกว่าหรือเท่ากับลำดับที่จะเพิ่มก็ให้ขยับขึ้น 1
               sOrderOld = mCArray1.data(i, CONST_N_PART_ORDER)
               mCArray1.data(i, CONST_N_PART_ORDER) = Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) + 1
               '##### เช็ด grid เทียบเท่าว่ามีป่ะถ้ามีให้ขยับด้วย
               Call Change_Order_Grid_Compare(sOrderOld, mCArray1.data(i, CONST_N_PART_ORDER))
            End If
         End If
      Next
   Else
      sOrderChange = Format_Number(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ORDER), 0, False)
      Call Edit_Change_Order(sOrderChange, sNewOrder)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertFirstOrder")
   err.Raise gErrhandler.LastErrNo, "InsertFirstOrder", gErrhandler.LastErrMsg
End Sub

Private Sub InsertLastOrder(ByVal blnAdd As Boolean, ByVal sNewOrder As String)
On Error GoTo ErrHandle

   Dim iRow As Long, i As Long
   Dim sOrderOld As String, sOrderChange As String

   If blnAdd Then 'เพิ่ม
      '############### แทรกลำดับที่สุดท้าย
      iRow = mCArray1.FindItem(CONST_N_PART_ORDER, sNewOrder)
      If iRow > 0 Then
         '#### เท่ากับลำดับที่จะเพิ่มก็ให้ขยับขึ้น 1
         sOrderOld = mCArray1.data(iRow, CONST_N_PART_ORDER)
         mCArray1.data(iRow, CONST_N_PART_ORDER) = Val(Format_Number(mCArray1.data(iRow, CONST_N_PART_ORDER), 0, False)) + 1
         '##### เช็ด grid เทียบเท่าว่ามีป่ะถ้ามีให้ขยับด้วย
         Call Change_Order_Grid_Compare(sOrderOld, mCArray1.data(iRow, CONST_N_PART_ORDER))
      
      End If
   Else 'แก้ไข
      sOrderChange = Format_Number(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ORDER), 0, False)
      Call Edit_Change_Order(sOrderChange, sNewOrder)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertLastOrder")
   err.Raise gErrhandler.LastErrNo, "InsertLastOrder", gErrhandler.LastErrMsg
End Sub

Private Sub Edit_Change_Order(ByVal sOrderChange As String, ByVal sNewOrder As String)
On Error GoTo ErrHandle

   Dim i As Long
   Dim iCurrentRow As Long
   Dim sOldOrder As String

   iCurrentRow = grdData1.RowIndex(grdData1.row)

   If Val(sNewOrder) > Val(sOrderChange) Then 'ลำดับที่ใหม่มากกว่าลำดับเดิม
      For i = 1 To mCArray1.ItemCount
         If iCurrentRow <> i Then
            If (Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) > Val(sOrderChange)) _
               And (Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) <= Val(sNewOrder)) Then 'ตัวนั้นต้องมากกว่าลำดับตำแหน่งที่เปลี่ยนและต้องน้อยกว่าเท่ากับลำดับใหม่
            
               sOldOrder = Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)
               mCArray1.data(i, CONST_N_PART_ORDER) = Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) - 1
               Call Change_Order_Grid_Compare(sOldOrder, mCArray1.data(i, CONST_N_PART_ORDER))
            
            End If
         Else
            sOldOrder = Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)
            Call Change_Order_Grid_Compare(sOldOrder, sNewOrder)
         End If
      Next
   ElseIf Val(sNewOrder) < Val(sOrderChange) Then 'ลำดับที่ใหม่น้อยกว่าลำดับเดิม

      For i = 1 To mCArray1.ItemCount
         If iCurrentRow <> i Then
            If Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) < Val(sOrderChange) _
               And (Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) >= Val(sNewOrder)) Then 'ตัวนั้นต้องน้อยกว่าลำดับตำแหน่งที่เปลี่ยนและต้องมากกว่าเท่ากับลำดับใหม่
            
               sOldOrder = Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)
               mCArray1.data(i, CONST_N_PART_ORDER) = Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) + 1
               Call Change_Order_Grid_Compare(sOldOrder, mCArray1.data(i, CONST_N_PART_ORDER))
            
            End If
         Else
            sOldOrder = Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)
            Call Change_Order_Grid_Compare(sOldOrder, sNewOrder)
         End If
      Next

   Else 'ลำดับที่ใหม่เท่ากับลำดับเดิม
      '-----------
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Edit_Change_Order")
   err.Raise gErrhandler.LastErrNo, "Edit_Change_Order", gErrhandler.LastErrMsg
End Sub

Private Sub InsertOtherOrder(ByVal blnAdd As Boolean, ByVal sNewOrder As String)
On Error GoTo ErrHandle

   Dim i As Long
   Dim sOrderOld As String, sOrderCurrent As String
   Dim sOrderChange As String
   '############### แทรกลำดับที่ใดๆ
   If blnAdd Then
      For i = 1 To mCArray1.ItemCount
         sOrderCurrent = Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)
         If Val(sOrderCurrent) >= Val(sNewOrder) Then
            '#### มากกว่าหรือเท่ากับลำดับที่จะเพิ่มก็ให้ขยับขึ้น 1
            sOrderOld = mCArray1.data(i, CONST_N_PART_ORDER)
            mCArray1.data(i, CONST_N_PART_ORDER) = Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) + 1
            '##### เช็ด grid เทียบเท่าว่ามีป่ะถ้ามีให้ขยับด้วย
            Call Change_Order_Grid_Compare(sOrderOld, mCArray1.data(i, CONST_N_PART_ORDER))
         Else
            '----- น้อยกว่าคงเดิม
         End If
      Next
   Else
      sOrderChange = Format_Number(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ORDER), 0, False)
      Call Edit_Change_Order(sOrderChange, sNewOrder)
   
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertOtherOrder")
   err.Raise gErrhandler.LastErrNo, "InsertOtherOrder", gErrhandler.LastErrMsg
End Sub

Private Sub SortOrder(ByVal blnAdd As Boolean, ByVal sNewOrder As String)
On Error GoTo ErrHandle

   Dim i As Long

   sNewOrder = Format_Number(sNewOrder, 0, False)

   If blnAdd Then   ' ############# จากการเพิ่ม
      If mCArray1.ItemCount = 0 Then  ' ไม่มีเลย
         Exit Sub  ' ใช้ได้เลย
      ElseIf (mCArray1.ItemCount < Val(sNewOrder)) And _
         ((Val(sNewOrder) - mCArray1.ItemCount) = 1) Then     'ถ้าแถวใหม่มากกว่าอยู่ 1 ลำดับ ok
         Exit Sub  ' ใช้ได้เลย
      End If
      
   Else ' ############# จาการแก้ไข
   
      If Val(Format_Number(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ORDER), 0, False)) _
         = Val(sNewOrder) Then Exit Sub  ' ถ้าแก้แถวเดียวกันไม่ต้องทำไร
  
   End If

   '################# step check ###########################
   If Val(sNewOrder) = 1 Then  ' แทรกลำดับที่1
      Call InsertFirstOrder(blnAdd, sNewOrder)
   ElseIf Val(sNewOrder) = mCArray1.ItemCount Then   ' แทรกลำดับที่สุดท้าย
      Call InsertLastOrder(blnAdd, sNewOrder)
   Else  'แทรกลำดับใดๆ
      Call InsertOtherOrder(blnAdd, sNewOrder)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SortOrder")
   err.Raise gErrhandler.LastErrNo, "SortOrder", gErrhandler.LastErrMsg
End Sub

Private Sub DeleteOrder()
On Error GoTo ErrHandle

   Dim i As Long
   Dim sOrderDelete As String
   
   sOrderDelete = Format_Number(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ORDER), 0, False)
   Call Delete_Change_Order(sOrderDelete)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteOrder")
   err.Raise gErrhandler.LastErrNo, "DeleteOrder", gErrhandler.LastErrMsg
End Sub

Private Sub Delete_Change_Order(ByVal sOrderDelete As String)
On Error GoTo ErrHandle

   Dim i As Long
   Dim iCurrentRow As Long, iRow As Long
   Dim sOldOrder As String

   iCurrentRow = grdData1.RowIndex(grdData1.row)

   For i = 1 To mCArray1.ItemCount
      If iCurrentRow <> i Then
         If (Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) > Val(sOrderDelete)) Then
            sOldOrder = Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)
            mCArray1.data(i, CONST_N_PART_ORDER) = Val(Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)) - 1
            Call Change_Order_Grid_Compare(sOldOrder, mCArray1.data(i, CONST_N_PART_ORDER))
         End If
      Else
         sOldOrder = Format_Number(mCArray1.data(i, CONST_N_PART_ORDER), 0, False)
         iRow = mCArray2.FindItem(CONST_M_PART_ORDER, sOldOrder)
         If iRow > 0 Then
            If Val(mCArray2.data(iRow, CONST_M_DESC_CHECK)) = 0 Then
               mCArray2.Remove (iRow)
            End If
         End If
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Delete_Change_Order")
   err.Raise gErrhandler.LastErrNo, "Delete_Change_Order", gErrhandler.LastErrMsg
End Sub

Private Sub clear_Check_Grid2()
On Error GoTo ErrHandle

   Dim i As Long

   For i = 1 To mCArray2.ItemCount
      mCArray2.data(i, CONST_M_DESC_CHECK) = ""
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clear_Check_Grid2")
   err.Raise gErrhandler.LastErrNo, "clear_Check_Grid2", gErrhandler.LastErrMsg
End Sub

Private Sub Add_Data_To_GridOrder(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle

   Dim iRow As Long
   Dim pData(CONST_N_COL_COUNT) As String

   If optFor_repair_S.value = True Then
      If OptStock_Lubricate.value = True Then
         If txtPart_type_code.Text = PART_TYPE_LUBRICATE Then
            Call GetResMsg(0, "ไม่สามารถบันทึกข้อมูลได้เนื่องจาก การเบิกเพื่อ Stock แบบ เข้าโรงงาน/หน่วยหล่อลื่น ไม่สามารถเลือกรหัสประเภทพัสดุ 04 ได้" & vbCrLf & "ถ้าต้องการเลือกรหัสประเภทพัสดุ 04 ให้สร้างใบเบิกแบบ เข้าคลังพัสดุ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT:
         End If
      End If
      
      mEq_system_id = -1
   End If
   
   pData(CONST_N_PART_ORDER) = txtPart_order.Text
   pData(CONST_N_MAKE_CODE) = txtMake_code.Text
   pData(CONST_N_PART_CODE) = txtPart_code.Text
   pData(CONST_N_PART_NAME) = txtPart_name.Text
   pData(CONST_N_PART_TYPE_CODE) = txtPart_type_code.Text
   pData(CONST_N_UNIT_SHORT_NAME) = mUnit_short_name
   pData(CONST_N_QUANTITY) = Format_Number(Trim(txtQuantity.Text), 0, True)
   pData(CONST_N_PART_ID) = mPart_ID
   pData(CONST_N_EQ_SYSTEM_ID) = mEq_system_id
   pData(CONST_N_EQ_SYSTEM_CODE) = txtEq_system_no.Text
   pData(CONST_N_EQ_SYSTEM_NAME) = txtEq_system_name.Text
   pData(CONST_N_MAKE_NAME) = txtMake_name.Text
   pData(CONST_N_PART_TYPE_NAME) = txtPart_type_name.Text
   
   Call SortOrder(blnAdd, pData(CONST_N_PART_ORDER))
   Call clear_Check_Grid2
   
   If blnAdd Then
      mCArray1.Add pData
      mCGridEx1.Rebind
      grdData1.row = grdData1.ItemCount
      mCGridEx2.Rebind
      Call FillDataGrdData2
   Else
      iRow = grdData1.row
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ORDER) = pData(CONST_N_PART_ORDER)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_MAKE_CODE) = pData(CONST_N_MAKE_CODE)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_CODE) = pData(CONST_N_PART_CODE)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_NAME) = pData(CONST_N_PART_NAME)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_TYPE_CODE) = pData(CONST_N_PART_TYPE_CODE)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_UNIT_SHORT_NAME) = pData(CONST_N_UNIT_SHORT_NAME)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_QUANTITY) = pData(CONST_N_QUANTITY)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ID) = pData(CONST_N_PART_ID)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_ID) = pData(CONST_N_EQ_SYSTEM_ID)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_CODE) = pData(CONST_N_EQ_SYSTEM_CODE)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_NAME) = pData(CONST_N_EQ_SYSTEM_NAME)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_MAKE_NAME) = pData(CONST_N_MAKE_NAME)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_TYPE_NAME) = pData(CONST_N_PART_TYPE_NAME)
      mCGridEx1.Rebind  ' Rebind เพราะว่า SortOrder เปลี่ยนแปลงลำดับทั้ง Grid
      grdData1.row = iRow
      mCGridEx2.Rebind
      Call FillDataGrdData2
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridOrder")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridOrder", gErrhandler.LastErrMsg
End Sub

Private Sub Add_Data_To_GridDesc(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle

   Dim iRow As Long
   Dim pData(CONST_M_COL_COUNT) As String

   pData(CONST_M_PART_ORDER) = Trim$(txtDesc_part_order.Text)
   pData(CONST_M_DESC_SPECIES) = Trim$(txtDesc_species.Text)
   pData(CONST_M_DESC_TYPE) = Trim$(txtDesc_type.Text)
   pData(CONST_M_DESC_MODEL) = Trim(txtdesc_model.Text)
   pData(CONST_M_DESC_PART_NO) = Trim(txtDesc_part_no.Text)
   pData(CONST_M_DESC_OTHER) = Trim$(txtDesc_other.Text)
   pData(CONST_M_DESC_CHECK) = ""
   
   If blnAdd Then
      mCArray2.Add pData
      mCGridEx2.Rebind
      grdData2.row = grdData2.ItemCount
   Else
      iRow = grdData2.row
      mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_PART_ORDER) = pData(CONST_M_PART_ORDER)
      mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_SPECIES) = pData(CONST_M_DESC_SPECIES)
      mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_TYPE) = pData(CONST_M_DESC_TYPE)
      mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_MODEL) = pData(CONST_M_DESC_MODEL)
      mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_PART_NO) = pData(CONST_M_DESC_PART_NO)
      mCArray2.data(grdData2.RowIndex(grdData2.row), CONST_M_DESC_OTHER) = pData(CONST_M_DESC_OTHER)
      mCGridEx2.RefreshRowIndex (grdData2.row)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridDesc")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridDesc", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   Dim temp_code As String
   Dim temp_sub As String

   If Len(Trim$(txtDoc_no.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่ พ.1-04"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If txtDoc_no.Enabled Then
         txtDoc_no.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Not Validate_Date(mskDoc_date.Text, True, , "วันที่ พ.1-04") Then
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      If mskDoc_date.Enabled And mskDoc_date.Visible Then
         mskDoc_date.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(mP608Date) > 0 Then
      If DateCompare(mP608Date, mskDoc_date.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ พ.1-04 ", " วันที่ พ.1-04 ต้องไม่น้อยกว่าวันที่ให้บริการ (" & mP608Date & ")"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskDoc_date.Enabled Then
            mskDoc_date.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(mP405StartDate) > 0 Then
      If DateCompare(mP405StartDate, mskDoc_date.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่ พ.1-04 ", " วันที่ พ.1-04 ต้องไม่น้อยกว่าวันที่เริ่มงาน พ.4-05 (" & mP405StartDate & ")"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskDoc_date.Enabled Then
            mskDoc_date.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtPeriod.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "งวด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If txtPeriod.Enabled Then
         txtPeriod.SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not IsNumeric(Trim$(txtPeriod.Text)) Then
         MsgBox GetMsg(Invalid_Data, "งวด"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(0) = True
         SmartTab1.DrawImage
         If mskDoc_date.Enabled Then
            mskDoc_date.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Len(Trim$(txtYear.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskDoc_date.Enabled Then
         mskDoc_date.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If optFor_repair_R.value = True Then
      If optFor_job_R.value = True Then
         If Len(Trim$(txtP405.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "อ้างถึงพ.4-05"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            SmartTab1.DrawImage
            If txtP405.Enabled Then
               txtP405.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If InStr(MskMachineID.Text, "_") > 0 Then
            MsgBox GetMsg(Invalid_Data, "อ้างถึงพ.4-05"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            SmartTab1.DrawImage
            If txtP405.Enabled Then
               txtP405.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Len(Trim$(txtP601.Text)) = 0 Then
            MsgBox GetMsg(Invalid_Data, "อ้างถึงพ.4-05"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            SmartTab1.DrawImage
            If txtP405.Enabled Then
               txtP405.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
      Else
         If Len(Trim$(txtP608.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "อ้างถึงพ.6-08"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            SmartTab1.DrawImage
            If txtP608.Enabled Then
               txtP608.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If InStr(MskMachineID.Text, "_") > 0 Then
            MsgBox GetMsg(Invalid_Data, "อ้างถึงพ.6-08"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            SmartTab1.DrawImage
            If txtP608.Enabled Then
               txtP608.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If mCArray1.ItemCount <= 0 Then
      ValidateData = False
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายการอะไหล่ที่ใช้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If grdData1.Enabled Then grdData1.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(cboRequestName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อผู้ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If cboRequestName.Enabled Then
         cboRequestName.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtRequest_position.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If txtRequest_position.Enabled Then
         txtRequest_position.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Not Validate_Date(mskDate_Request.Text, True, , "วันที่เบิก") Then
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      If mskDate_Request.Enabled And mskDate_Request.Visible Then
         mskDate_Request.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If chkApprove.value = 1 Then
      If Len(Trim$(cboApproveName.Text)) = 0 Then   '***** ผู้อนุมัติ
         MsgBox GetMsg(Missing_Data, "ผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(0) = True
         SmartTab1.DrawImage
         If cboApproveName.Enabled Then
            cboApproveName.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      If Len(Trim$(txtApprove_position.Text)) = 0 Then   '***** ตำแหน่งผู้อนุมัติ
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(0) = True
         SmartTab1.DrawImage
         If txtApprove_position.Enabled Then
            txtApprove_position.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If

      If Not Validate_Date(mskDate_approve.Text, True, , "วันที่อนุมัติ") Then '***** วันที่อนุมัติ
         Me.Enabled = True
         SmartTab1.Selected(0) = True
         If mskDate_approve.Enabled And mskDate_approve.Visible Then
            mskDate_approve.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If DateCompare(mskDoc_date.Text, mskDate_approve.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่อนุมัติ", " วันที่อนุมัติต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskDate_approve.Enabled Then
            mskDate_approve.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
   Else
      If GetLenght(cboApproveName.Text) > 0 Or GetLenght(txtApprove_position.Text) > 0 Then
         If Len(Trim$(cboApproveName.Text)) = 0 Then   '***** ผู้อนุมัติ
            MsgBox GetMsg(Missing_Data, "ผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            SmartTab1.DrawImage
            If cboApproveName.Enabled Then
               cboApproveName.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         If Len(Trim$(txtApprove_position.Text)) = 0 Then   '***** ตำแหน่งผู้อนุมัติ
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            SmartTab1.DrawImage
            If txtApprove_position.Enabled Then
               txtApprove_position.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If chkReceive.value = vbChecked Then
      If Not mskDate_Receive.Text = gConstMskDate Then
         If Not Validate_Date(mskDate_approve.Text, True, , "วันที่อนุมัติ") Then '***** วันที่อนุมัติ
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            If mskDate_approve.Enabled And mskDate_approve.Visible Then
               mskDate_approve.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If DateCompare(mskDoc_date.Text, mskDate_approve.Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่อนุมัติ", " วันที่อนุมัติต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskDate_approve.Enabled Then
               mskDate_approve.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If MainMode = Edit Then
      Select Case mDOC_STATUS
         Case CONST_DOC_STATUS_APPROVE
            If mFlag_Partial_Rec = gSTATUS_OK Then
               ValidateData = True
            End If
         Case CONST_DOC_STATUS_OPEN
            ValidateData = True
      End Select

   End If
   
   'Validate Officer
   Call cls.AddCombo(cboRequestName)
   Call cls.AddCombo(cboApproveName)
   If Not cls.Validate Then
      ValidateData = False
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim sData As String
   Dim Flag_change_engine As String
   Dim Flag_approve As String
   Dim sEq_system_id As String
   Dim sDesc As String
   Dim sEstimate As String
   Dim i As Long
   Dim RowCount As Long

   InsertData = False
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDoc_no.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(Trim$(mskDoc_date.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(Trim$(mskDoc_date.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PERIOD", Trim$(txtPeriod.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDoc_date.Text)) Then GoTo BEFORE_EXIT
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_REPAIR", CONST_FLAG_FOR_REPAIR_R) Then GoTo BEFORE_EXIT
      If optFor_job_R.value = True Then
         If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_REPAIR) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDOH_ID) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_LUBRICATE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", mSERVICE_TABLE_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDOH_ID) Then GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_REPAIR", CONST_FLAG_FOR_REPAIR_S) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_LUBRICATE) Then GoTo BEFORE_EXIT
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If optSame_org_Y.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_SAME_ORG", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, lngSin, "FLAG_SAME_ORG", "N") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "FLAG_RETURN_OLD", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_NAME", Trim$(cboRequestName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_POSITION", Trim$(txtRequest_position.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_DATE", DateDMY2YMD(Trim$(mskDate_Request.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_POSITION", Trim$(txtApprove_position.Text)) Then GoTo BEFORE_EXIT
   
   If chkApprove.value = 1 Then
      Flag_approve = "Y"
      If Not SASDAddVar(gSASc, lngSin, "FLAG_APPROVE", Flag_approve) Then GoTo BEFORE_EXIT
      If mskDate_approve.Text <> gConstMskDate Then
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_DATE", DateDMY2YMD(Trim$(mskDate_approve.Text))) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_DATE", "") Then GoTo BEFORE_EXIT
      End If
   Else
      Flag_approve = "N"
      If Not SASDAddVar(gSASc, lngSin, "FLAG_APPROVE", Flag_approve) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "APPROVE_DATE", "") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePos.Text)) Then GoTo BEFORE_EXIT
   If chkReceive.value = vbChecked Then
      If Not SASDAddVar(gSASc, lngSin, "RECEIVE_DATE", DateDMY2YMD(Trim$(mskDate_Receive.Text))) Then GoTo BEFORE_EXIT
   End If

   If SystemCode = CONST_SYSTEM_CODE_E4 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_COMPONENT", IIf(chkComponent.value, FLAG_COMPONENT_YES, FLAG_COMPONENT_NO)) Then GoTo BEFORE_EXIT
   ElseIf SystemCode = CONST_SYSTEM_CODE_E3 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_COMPONENT", FLAG_COMPONENT_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "FLAG_OVERHAUL", IIf(IIf(chkOvh.Visible, chkOvh.value, mFlagOverHaul), FLAG_OVERHAUL_YES, FLAG_OVERHAUL_NO)) Then GoTo BEFORE_EXIT

   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
      If Len(Trim$(mCArray1.data(i, CONST_N_PART_ORDER))) > 0 Then
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ORDER_N", Trim$(mCArray1.data(i, CONST_N_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", Trim$(mCArray1.data(i, CONST_N_PART_ID)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "EQ_SYSTEM_ID", Trim$(mCArray1.data(i, CONST_N_EQ_SYSTEM_ID)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(Trim$(mCArray1.data(i, CONST_N_QUANTITY)), 0, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT

   RowCount = 0
   For i = 1 To mCArray2.ItemCount
      If Len(Trim$(mCArray2.data(i, CONST_M_PART_ORDER))) > 0 Then
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ORDER_M", Trim$(mCArray2.data(i, CONST_M_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_SPECIES", Trim$(mCArray2.data(i, CONST_M_DESC_SPECIES)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_TYPE", Trim$(mCArray2.data(i, CONST_M_DESC_TYPE)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_MODEL", Trim$(mCArray2.data(i, CONST_M_DESC_MODEL)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_PART_NO", Trim$(mCArray2.data(i, CONST_M_DESC_PART_NO)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_OTHER", Trim$(mCArray2.data(i, CONST_M_DESC_OTHER)), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i

   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT_M", CStr(RowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E3_InsPartReq", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   mDOC_NO = Trim$(txtDoc_no.Text)
   
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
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
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID", mPart_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "LAST_JOURNAL", DateDMY2YMD(CONST_INITIAL_DATE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BAL_FORWARD", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "TOT_STOCK", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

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
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Sub SetCheckStatus()
On Error GoTo ErrHandle
   
   cmdSave3.Visible = True
   cmdSave3.Enabled = cBoolTag(cmdSave3.tag)
   chkPartial_complete.value = 0
   chkPartial_close.value = 0
   chkPartial_cancel1.value = 0
   chkPartial_cancel2.value = 0
   chkPartial_complete.Enabled = False
   chkPartial_close.Enabled = False
   chkPartial_cancel1.Enabled = False
   chkPartial_cancel2.Enabled = False
   Select Case mDOC_STATUS
      Case gReqStatus.Close
         If ((mFlag_Partial_Rec = gSTATUS_OK) And (mFlag_Partial_Close = gSTATUS_OK)) Then
            chkPartial_close.value = 1
            chkPartial_close.Enabled = True
         Else
            chkPartial_complete.value = 1
            cmdSave3.Visible = True
         End If
      Case gReqStatus.Cancel
         If (mFlag_Partial_Rec = gSTATUS_OK) Then
            chkPartial_cancel2.value = 1
            chkPartial_cancel2.Enabled = True
         Else
            chkPartial_cancel1.value = 1
            chkPartial_cancel1.Enabled = True
         End If
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         'cmdReturn_save.enabled = False
      Case gReqStatus.Approve
         If (mFlag_Partial_Rec = gSTATUS_OK) Then
            chkPartial_close.Enabled = True
            chkPartial_cancel1.Enabled = False
            chkPartial_cancel2.Enabled = True
         Else
            chkPartial_cancel1.Enabled = True
         End If
      Case gReqStatus.Open
         cmdSave3.Visible = False
      Case gReqStatus.Procument
         cmdSave3.Enabled = False
   End Select
   
   txtReturn_remark.Locked = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCheckStatus")
   err.Raise gErrhandler.LastErrNo, "SetCheckStatus", gErrhandler.LastErrMsg
End Sub

Private Function SetStatusMode() As Boolean
On Error GoTo ErrHandle

   If StatusMode = Ready Then
      If grdData3.ItemCount > 0 Then
         cmdSave3.Enabled = cBoolTag(cmdSave3.tag)
         'cmdReturn_save.enabled = cBoolTag('cmdReturn_save.Tag)
         cmdCancel3.Enabled = False
         cmdCancel3.Visible = False
         txtReturn_quantity.Locked = False
      Else
         cmdSave3.Enabled = False
         'cmdReturn_save.enabled = False
         cmdCancel3.Enabled = False
         cmdCancel3.Visible = False
         txtReturn_quantity.Locked = True
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetStatusMode")
   err.Raise gErrhandler.LastErrNo, "SetStatusMode", gErrhandler.LastErrMsg
End Function

Private Sub SetBCheck(bdata As Boolean)
On Error GoTo ErrHandle

   chkPartial_complete.Enabled = bdata
   chkPartial_close.Enabled = bdata
   chkPartial_cancel1.Enabled = bdata
   chkPartial_cancel2.Enabled = bdata
   txtReturn_remark.Locked = Not bdata

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetBCheck")
   err.Raise gErrhandler.LastErrNo, "SetBCheck", gErrhandler.LastErrMsg
End Sub

Private Function CloseProcument()
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long

   CloseProcument = False
   
   If Len(Trim$(txtReturn_remark.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเหตุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtReturn_remark.Enabled Then
         txtReturn_remark.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID", mPart_Req_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "CANCEL_REMARK", Trim$(txtReturn_remark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
      
   If Not CallService(gSASc, "E3_ClosePartReq", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   CloseProcument = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloseProcument")
   err.Raise gErrhandler.LastErrNo, "CloseProcument", gErrhandler.LastErrMsg
End Function

Private Function UpdateStatus() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long

   UpdateStatus = False
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDoc_date.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID", mPart_Req_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "CANCEL_REMARK", Trim$(txtReturn_remark.Text)) Then GoTo BEFORE_EXIT
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", "") Then GoTo BEFORE_EXIT
   Else
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then GoTo BEFORE_EXIT
      End If
   End If
      
   If Not CallService(gSASc, "E3_UpdPartReqStatus", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   UpdateStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateStatus")
   err.Raise gErrhandler.LastErrNo, "UpdateStatus", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim sData As String
   Dim Flag_change_engine As String
   Dim Flag_approve As String
   Dim sEq_system_id As String
   Dim sDesc As String
   Dim sEstimate As String
   Dim i As Long
   Dim RowCount As Long

   UpdateData = False
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID", mPart_Req_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDoc_no.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(Trim$(mskDoc_date.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(Trim$(mskDoc_date.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PERIOD", Trim$(txtPeriod.Text)) Then GoTo BEFORE_EXIT
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_REPAIR", CONST_FLAG_FOR_REPAIR_R) Then GoTo BEFORE_EXIT
      If optFor_job_R.value = True Then
         If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_REPAIR) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDOH_ID) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_LUBRICATE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", mSERVICE_TABLE_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDOH_ID) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If optFor_repair_S.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_REPAIR", CONST_FLAG_FOR_REPAIR_S) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_LUBRICATE) Then GoTo BEFORE_EXIT
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If optSame_org_Y.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_SAME_ORG", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, lngSin, "FLAG_SAME_ORG", "N") Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "DOC_REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "FLAG_RETURN_OLD", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_NAME", Trim$(cboRequestName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_POSITION", Trim$(txtRequest_position.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REQUEST_DATE", DateDMY2YMD(Trim$(mskDate_Request.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "APPROVE_POSITION", Trim$(txtApprove_position.Text)) Then GoTo BEFORE_EXIT
   
   If chkApprove.value = 1 Then
      Flag_approve = "Y"
      If Not SASDAddVar(gSASc, lngSin, "FLAG_APPROVE", Flag_approve) Then GoTo BEFORE_EXIT
      If mskDate_approve.Text <> gConstMskDate Then
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_DATE", DateDMY2YMD(Trim$(mskDate_approve.Text))) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSASc, lngSin, "APPROVE_DATE", "") Then GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", CONST_DOC_STATUS_APPROVE) Then GoTo BEFORE_EXIT
   Else
      Flag_approve = "N"
      If Not SASDAddVar(gSASc, lngSin, "FLAG_APPROVE", Flag_approve) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "APPROVE_DATE", "") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", CONST_DOC_STATUS_OPEN) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_NAME", Trim$(cboReceiveName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "RECEIVE_POSITION", Trim$(txtReceivePos.Text)) Then GoTo BEFORE_EXIT
   If chkReceive.value = vbChecked Then
      If Not SASDAddVar(gSASc, lngSin, "RECEIVE_DATE", DateDMY2YMD(Trim$(mskDate_Receive.Text))) Then GoTo BEFORE_EXIT
   End If

   If SystemCode = CONST_SYSTEM_CODE_E4 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_COMPONENT", IIf(chkComponent.value, FLAG_COMPONENT_YES, FLAG_COMPONENT_NO)) Then GoTo BEFORE_EXIT
   ElseIf SystemCode = CONST_SYSTEM_CODE_E3 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_COMPONENT", FLAG_COMPONENT_NO) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "FLAG_OVERHAUL", IIf(IIf(chkOvh.Visible, chkOvh.value, mFlagOverHaul), FLAG_OVERHAUL_YES, FLAG_OVERHAUL_NO)) Then GoTo BEFORE_EXIT

   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
      If Len(Trim$(mCArray1.data(i, CONST_N_PART_ORDER))) > 0 Then
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ORDER_N", Trim$(mCArray1.data(i, CONST_N_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", Trim$(mCArray1.data(i, CONST_N_PART_ID)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "EQ_SYSTEM_ID", Trim$(mCArray1.data(i, CONST_N_EQ_SYSTEM_ID)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(Trim$(mCArray1.data(i, CONST_N_QUANTITY)), 0, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT

   RowCount = 0
   For i = 1 To mCArray2.ItemCount
      If Len(Trim$(mCArray2.data(i, CONST_M_PART_ORDER))) > 0 Then
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ORDER_M", Trim$(mCArray2.data(i, CONST_M_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_SPECIES", Trim$(mCArray2.data(i, CONST_M_DESC_SPECIES)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_TYPE", Trim$(mCArray2.data(i, CONST_M_DESC_TYPE)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_MODEL", Trim$(mCArray2.data(i, CONST_M_DESC_MODEL)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_PART_NO", Trim$(mCArray2.data(i, CONST_M_DESC_PART_NO)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "DESC_OTHER", Trim$(mCArray2.data(i, CONST_M_DESC_OTHER)), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i

   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT_M", CStr(RowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E3_UpdPartReq", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   mDOC_NO = Trim$(txtDoc_no.Text)
   
   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function UpdateReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long

   UpdateReturn = False
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDoc_date.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID", mPart_Req_ID) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "PART_ID", mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_PART_ID)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "INV_D_ID", mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_INV_D_ID)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "UNIT_PRICE", Format_Number(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_UNIT_PRICE), 2, False)) Then GoTo BEFORE_EXIT:
   If Not SASDAddVar(gSASc, lngSin, "RETURN_QUANTITY", Trim$(txtReturn_quantity.Text)) Then GoTo BEFORE_EXIT:
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", "") Then GoTo BEFORE_EXIT:
   Else
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then GoTo BEFORE_EXIT:
      Else
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then GoTo BEFORE_EXIT:
      End If
   End If
      
   If Not CallService(gSASc, "E3_ReturnPartReq", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   UpdateReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateReturn")
   err.Raise gErrhandler.LastErrNo, "UpdateReturn", gErrhandler.LastErrMsg
End Function

Private Sub SetButtonEvent()
On Error GoTo ErrHandle

   'If mCArray4.ItemCount > 0 Then
   If mCntPartPay > 0 Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   Else
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonEvent")
   err.Raise gErrhandler.LastErrNo, "SetButtonEvent", gErrhandler.LastErrMsg
End Sub

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim mServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long

   DeleteData = False
   
   mServiceName = "E3_DelPartReq"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID", mPart_Req_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDoc_date.Text)) Then GoTo BEFORE_EXIT
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", "") Then GoTo BEFORE_EXIT:
   Else
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then GoTo BEFORE_EXIT:
      Else
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not CallService(gSASc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub txtPart_code_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPart_Name(True) Then
      If blnGetPartInvtory2 Then
         If Not GetPartInvtory2 Then
            Call GetResMsg(0, GetMsg(No_Data_Found, "หมายเลขพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      Else
         GoTo BEFORE_EXIT
      End If
   End If
      
   Me.Enabled = True
   If txtPart_code.Enabled Then
      Call SetHighLightTextBox(txtPart_code)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_order_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPart_order)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_order_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetEditFlagSameOrg()
On Error GoTo ErrHandle

   If mDOC_STATUS = CONST_DOC_STATUS_OPEN Then
      optSame_org_Y.Enabled = True
      optSame_org_N.Enabled = True
   Else
      optSame_org_Y.Enabled = False
      optSame_org_N.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEditFlagSameOrg")
   err.Raise gErrhandler.LastErrNo, "SetEditFlagSameOrg", gErrhandler.LastErrMsg
End Sub

Private Function ChkDupInGrd() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long

   ChkDupInGrd = False
   
   For i = 0 To mCArray1.ItemCount
      For j = 0 To mCArray1.ItemCount
         If i <> j Then
            If Val(mCArray1.data(i, CONST_N_PART_ORDER)) = Val(mCArray1.data(j, CONST_N_PART_ORDER)) Then
               MsgBox GetMsg(Duplicate_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               SmartTab1.Selected(0) = True
               SmartTab1.DrawImage
               grdData1.row = j
               Call grdData1_RowColChange(grdData1.row, grdData1.COL)
               If txtPart_order.Enabled Then
                  txtPart_order.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next j
   Next i
   
   ChkDupInGrd = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkDupInGrd")
   err.Raise gErrhandler.LastErrNo, "ChkDupInGrd", gErrhandler.LastErrMsg
End Function

Private Function ChkDupInGrd2() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long

   ChkDupInGrd2 = False
   
   For i = 0 To mCArray2.ItemCount
      For j = 0 To mCArray2.ItemCount
         If i <> j Then
            If Val(mCArray2.data(i, CONST_M_PART_ORDER)) = Val(mCArray2.data(j, CONST_M_PART_ORDER)) Then
               MsgBox GetMsg(Duplicate_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               SmartTab1.Selected(1) = True
               SmartTab1.DrawImage
               grdData2.row = j
               Call grdData2_RowColChange(grdData2.row, grdData2.COL)
               If txtDesc_part_order.Enabled Then
                  txtDesc_part_order.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next j
   Next i
   
   ChkDupInGrd2 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkDupInGrd2")
   err.Raise gErrhandler.LastErrNo, "ChkDupInGrd2", gErrhandler.LastErrMsg
End Function

Private Sub SetEnableTab(bEnabled As Boolean)
On Error GoTo ErrHandle

   cmdSave3.Enabled = cBoolTag(cmdSave3.tag) And bEnabled
   cmdCancel3.Enabled = bEnabled
   cmdCancel3.Visible = bEnabled
   chkPartial_complete.Enabled = bEnabled
   chkPartial_close.Enabled = bEnabled
   chkPartial_cancel1.Enabled = bEnabled
   chkPartial_cancel2.Enabled = bEnabled
   txtReturn_remark.Locked = Not bEnabled
   txtReturn_quantity.Locked = Not bEnabled

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableTab")
   err.Raise gErrhandler.LastErrNo, "SetEnableTab", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAllData()
On Error GoTo ErrHandle

   Dim UI As control

   For Each UI In Controls
      If TypeOf UI Is SmartTextBox Then
         If UI.name <> txtDoc_no.name Then
            UI.Text = ""
         End If
      ElseIf TypeOf UI Is MaskEdBox Then
         If UI.name = MskMachineID.name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               MskMachineID.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               MskMachineID.Text = gConstMachineFormat8
            End If
         Else
            UI.Text = gConstMskDate
         End If
      ElseIf TypeOf UI Is ComboBox Then
         UI.Text = ""
      ElseIf TypeOf UI Is ComboSelect Then
         UI.Text = ""
         UI.listindex = -1
      ElseIf TypeOf UI Is CheckBox Then
         UI.value = 0
      End If
   Next
   
   mP608Date = ""
   mBlnCanCloseProcument = False
   Call SetCmdCloseProcument

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub

Private Sub SetForFrm332()
On Error GoTo ErrHandle

   optFor_job_L.Enabled = False
   optFor_job_R.Enabled = False
   optFor_repair_R.Enabled = False
   optFor_repair_S.Enabled = False
   txtP608.Enabled = False
   cmdP608.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetForFrm332")
   err.Raise gErrhandler.LastErrNo, "SetForFrm332", gErrhandler.LastErrMsg
End Sub

Private Function ChkDataInGrd1() As Boolean
On Error GoTo ErrHandle

   Dim i As Long

   ChkDataInGrd1 = False
   
   For i = 1 To mCArray1.ItemCount
      If Len(mCArray1.data(i, CONST_N_EQ_SYSTEM_CODE)) = 0 Then
         MsgBox GetMsg(Missing_Data, "รหัสระบบลำดับที่ " & i & ""), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      
      If Len(mCArray1.data(i, CONST_N_EQ_SYSTEM_ID)) = 0 Then
         MsgBox GetMsg(Missing_Data, "รหัสระบบลำดับที่ " & i & ""), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      
      If Len(mCArray1.data(i, CONST_N_EQ_SYSTEM_NAME)) = 0 Then
         MsgBox GetMsg(Invalid_Data, "รหัสระบบลำดับที่ " & i & ""), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      
      If optFor_repair_S.value = True Then
         If OptStock_Lubricate.value = True Then
            If mCArray1.data(i, CONST_N_PART_TYPE_CODE) = PART_TYPE_LUBRICATE Then
               Call GetResMsg(0, "ไม่สามารถบันทึกข้อมูลได้เนื่องจาก การเบิกเพื่อ Stock แบบ เข้าโรงงาน/หน่วยหล่อลื่น ไม่สามารถเลือกรหัสประเภทพัสดุ 04 ได้" & vbCrLf & "ถ้าต้องการเลือกรหัสประเภทพัสดุ 04 ให้สร้างใบเบิกแบบ เข้าคลังพัสดุ", , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   Next i
   
   ChkDataInGrd1 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkDataInGrd1")
   err.Raise gErrhandler.LastErrNo, "ChkDataInGrd1", gErrhandler.LastErrMsg
End Function

Private Sub txtRequest_position_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRequest_position)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRequest_position_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReturn_quantity_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtReturn_quantity)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReturn_quantity_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReturn_remark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtReturn_remark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReturn_remark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetModeForJob()
On Error GoTo ErrHandle
      
   Select Case gFlagForJob
      Case FLAG_FOR_JOB_LUBRICATE_FLAG
         optFor_repair_R.Enabled = True
         optFor_repair_S.Enabled = True
         fraCaseStock.Visible = False
         Label1.Visible = True
         MskMachineID.Visible = True
         Frame11.Visible = True
         OptStock_Lubricate.Enabled = True
         optFor_job_L.Enabled = True
         optFor_job_R.Enabled = False
         OptStock_E7.Enabled = False
         Frame6.Visible = False
         Frame7.Visible = True
         optFor_repair_R.value = True
         optFor_job_L.value = True
      Case FLAG_FOR_JOB_REPAIR_FLAG
         optFor_repair_R.Enabled = True
         optFor_repair_S.Enabled = True
         fraCaseStock.Visible = False
         Label1.Visible = True
         MskMachineID.Visible = True
         Frame11.Visible = True
         OptStock_Lubricate.Enabled = True
         optFor_job_R.Enabled = True
         optFor_job_L.Enabled = False
         OptStock_E7.Enabled = False
         Frame6.Visible = True
         Frame7.Visible = False
         optFor_repair_R.value = True
         optFor_job_R.value = True
      Case CONST_FLAG_FOR_REPAIR_S
         optFor_repair_R.Enabled = False
         optFor_repair_S.Enabled = True
         fraCaseStock.Visible = True
         Label1.Visible = False
         MskMachineID.Visible = False
         Frame11.Visible = False
         Frame6.Visible = False
         Frame7.Visible = False
         OptStock_E7.Enabled = True
         OptStock_Lubricate.Enabled = False
         optFor_repair_S.value = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeForJob")
   err.Raise gErrhandler.LastErrNo, "SetModeForJob", gErrhandler.LastErrMsg
End Sub

Private Function CheckPartIdAlreadyInGrid(ByVal PartID As String, Optional ByVal EditIndex As Long = -1) As Boolean
   On Error GoTo BEFORE_EXIT

   Dim i As Long

   If EditIndex < 0 Then
      'Add
      For i = 1 To mCArray1.ItemCount
         If mCArray1.data(i, CONST_N_PART_ID) = PartID Then
            CheckPartIdAlreadyInGrid = True
            GoTo BEFORE_EXIT
         End If
      Next
   Else
      'Edit
      For i = 1 To mCArray1.ItemCount
         If i <> EditIndex Then
            If mCArray1.data(i, CONST_N_PART_ID) = PartID Then
               CheckPartIdAlreadyInGrid = True
               GoTo BEFORE_EXIT
            End If
         End If
      Next
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckPartIdAlreadyInGrid")
   err.Raise gErrhandler.LastErrNo, "SetModeForJob", gErrhandler.LastErrMsg
End Function

Private Function CheckStockBFIns() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   CheckStockBFIns = False
   
   strServiceName = "E3_ChkStockBFIns"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "R") Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   
   lngRowCount = 0
   For i = 1 To mCArray1.ItemCount
      If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray1(i, CONST_N_PART_ID), lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray1(i, CONST_N_QUANTITY), 0, False), lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", Trim$(str(lngRowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , , True, True) Then
      GoTo BEFORE_EXIT
   End If
   
   CheckStockBFIns = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CheckStockBFIns")
   err.Raise gErrhandler.LastErrNo, "CheckStockBFIns", gErrhandler.LastErrMsg
End Function

Private Sub cboRequestName_Change()
   txtRequest_position.Text = cboRequestName.Text2
End Sub

Private Sub cboRequestName_Click()
   txtRequest_position.Text = cboRequestName.Text2
End Sub

Private Sub cboApproveName_Change()
   txtApprove_position.Text = cboApproveName.Text2
End Sub

Private Sub cboApproveName_Click()
   txtApprove_position.Text = cboApproveName.Text2
End Sub

Private Sub cboReceiveName_Change()
   txtReceivePos.Text = cboReceiveName.Text2
End Sub

Private Sub cboReceiveName_Click()
   txtReceivePos.Text = cboReceiveName.Text2
End Sub

Private Sub SetCmdCloseProcument(Optional ByVal pBlnIgnSave3 As Boolean = False)
On Error GoTo ErrHandle

   cmdCloseProcument.Left = cmdSave3.Left
   cmdCloseProcument.Top = cmdSave3.Top
   
   If (cBoolTag(cmdCloseProcument.tag) And mBlnCanCloseProcument) Then
      cmdCloseProcument.Visible = True
      cmdCloseProcument.Enabled = True
      cmdSave3.Visible = False
   Else
      cmdCloseProcument.Visible = False
      If Not pBlnIgnSave3 Then
         cmdSave3.Visible = True
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCmdCloseProcument")
   err.Raise gErrhandler.LastErrNo, "SetCmdCloseProcument", gErrhandler.LastErrMsg
End Sub
