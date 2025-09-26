VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS422 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   6900
   ClientLeft      =   855
   ClientTop       =   2385
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraTab 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   90
      TabIndex        =   110
      Top             =   570
      Width           =   5085
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   0
         TabIndex        =   7
         Top             =   0
         Width           =   4935
         _ExtentX        =   9234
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
   End
   Begin VB.CommandButton cmdP405 
      Caption         =   "..."
      Height          =   315
      Left            =   11240
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   240
      Width           =   365
   End
   Begin VB.CommandButton cmdP601 
      Caption         =   "..."
      Height          =   315
      Left            =   6075
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   240
      Width           =   365
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   66
      Top             =   6600
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtP601 
      Height          =   315
      Left            =   4080
      TabIndex        =   3
      Top             =   240
      Width           =   1965
      _ExtentX        =   3466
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
   Begin EMS.SmartTextBox txtP405 
      Height          =   315
      Left            =   9240
      TabIndex        =   5
      Top             =   240
      Width           =   1965
      _ExtentX        =   3466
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
   Begin EMS.SmartTextBox txtEq_make_name 
      Height          =   315
      Left            =   1680
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   240
      Width           =   1095
      _ExtentX        =   1931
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
   Begin EMS.SmartTextBox txtEq_model_name 
      Height          =   315
      Left            =   2880
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   240
      Width           =   1095
      _ExtentX        =   1931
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
   Begin MSMask.MaskEdBox MskMachineID 
      Height          =   315
      Left            =   90
      TabIndex        =   0
      Top             =   240
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      Appearance      =   0
      BackColor       =   14936298
      Enabled         =   0   'False
      PromptChar      =   "_"
   End
   Begin VB.Frame fra2 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   5595
      Left            =   30
      TabIndex        =   70
      Top             =   930
      Visible         =   0   'False
      Width           =   11655
      Begin VB.OptionButton optObstacle_Y 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   9540
         TabIndex        =   54
         Top             =   3150
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.OptionButton optObstacle_N 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ยกเลิกการซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   10140
         TabIndex        =   55
         Top             =   3150
         Visible         =   0   'False
         Width           =   1395
      End
      Begin VB.CommandButton cmdCancel2 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10440
         TabIndex        =   65
         Top             =   5250
         Width           =   1100
      End
      Begin VB.CommandButton cmdSave2 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   9300
         TabIndex        =   64
         Top             =   5250
         Width           =   1100
      End
      Begin VB.CommandButton cmdEdit2 
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   120
         TabIndex        =   63
         Top             =   5250
         Width           =   1100
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H00E8EFE0&
         Caption         =   "จ้างซ่อม"
         Height          =   1455
         Left            =   60
         TabIndex        =   100
         Top             =   3720
         Width           =   3255
         Begin GridEX20.GridEX grdData3 
            Height          =   1095
            Left            =   120
            TabIndex        =   34
            Top             =   240
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   1931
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
            Column(1)       =   "frmEMSS422.frx":0000
            Column(2)       =   "frmEMSS422.frx":0104
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS422.frx":0218
            FormatStyle(2)  =   "frmEMSS422.frx":02F8
            FormatStyle(3)  =   "frmEMSS422.frx":0454
            FormatStyle(4)  =   "frmEMSS422.frx":0504
            FormatStyle(5)  =   "frmEMSS422.frx":05B8
            FormatStyle(6)  =   "frmEMSS422.frx":0690
            ImageCount      =   0
            PrinterProperties=   "frmEMSS422.frx":0748
         End
      End
      Begin VB.CheckBox chkClose 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ปิดงานซ่อม"
         Height          =   195
         Left            =   8400
         TabIndex        =   53
         Top             =   3210
         Width           =   1155
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้ซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   2475
         Left            =   4380
         TabIndex        =   82
         Top             =   60
         Width           =   7155
         Begin EMS.ComboSelect txtName 
            Height          =   315
            Left            =   4200
            TabIndex        =   38
            Top             =   1740
            Width           =   2835
            _ExtentX        =   5001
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
         Begin VB.ComboBox cbomin 
            Height          =   315
            ItemData        =   "frmEMSS422.frx":0920
            Left            =   2220
            List            =   "frmEMSS422.frx":0922
            TabIndex        =   40
            Top             =   2100
            Width           =   615
         End
         Begin VB.CommandButton cmdAdd_detail2 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   3390
            TabIndex        =   41
            Top             =   2100
            Width           =   1185
         End
         Begin VB.CommandButton cmdDel_detail2 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   5850
            TabIndex        =   43
            Top             =   2100
            Width           =   1185
         End
         Begin VB.CommandButton cmdPersonalID 
            Caption         =   "..."
            Height          =   315
            Left            =   2860
            TabIndex        =   37
            Top             =   1740
            Width           =   335
         End
         Begin EMS.SmartTextBox txtHour 
            Height          =   315
            Left            =   1200
            TabIndex        =   39
            Top             =   2100
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin GridEX20.GridEX grdData4 
            Height          =   1455
            Left            =   120
            TabIndex        =   35
            Top             =   240
            Width           =   6915
            _ExtentX        =   12197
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
            ColumnsCount    =   4
            Column(1)       =   "frmEMSS422.frx":0924
            Column(2)       =   "frmEMSS422.frx":0A48
            Column(3)       =   "frmEMSS422.frx":0B50
            Column(4)       =   "frmEMSS422.frx":0C58
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS422.frx":0D54
            FormatStyle(2)  =   "frmEMSS422.frx":0E34
            FormatStyle(3)  =   "frmEMSS422.frx":0F90
            FormatStyle(4)  =   "frmEMSS422.frx":1040
            FormatStyle(5)  =   "frmEMSS422.frx":10F4
            FormatStyle(6)  =   "frmEMSS422.frx":11CC
            ImageCount      =   0
            PrinterProperties=   "frmEMSS422.frx":1284
         End
         Begin MSMask.MaskEdBox mskPersonalID 
            Height          =   315
            Left            =   1200
            TabIndex        =   36
            Top             =   1740
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdEdit_detail2 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   4620
            TabIndex        =   42
            Top             =   2100
            Width           =   1185
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "นาที"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2895
            TabIndex        =   106
            Top             =   2160
            Width           =   300
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ช.ม."
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1755
            TabIndex        =   105
            Top             =   2160
            Width           =   300
         End
         Begin VB.Label lblPersonalID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประจำตัว"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   240
            TabIndex        =   85
            Top             =   1800
            Width           =   915
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ทำงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   645
            TabIndex        =   84
            Top             =   2160
            Width           =   450
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ-นามสกุล"
            Height          =   195
            Left            =   3330
            TabIndex        =   83
            Top             =   1800
            Width           =   825
         End
      End
      Begin VB.Frame Frame8 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ใบเบิกอะไหล่"
         Height          =   3435
         Left            =   60
         TabIndex        =   99
         Top             =   180
         Width           =   3975
         Begin GridEX20.GridEX grdData2 
            Height          =   3075
            Left            =   120
            TabIndex        =   33
            Top             =   240
            Width           =   3705
            _ExtentX        =   6535
            _ExtentY        =   5424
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
            Column(1)       =   "frmEMSS422.frx":145C
            Column(2)       =   "frmEMSS422.frx":1580
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS422.frx":1688
            FormatStyle(2)  =   "frmEMSS422.frx":1768
            FormatStyle(3)  =   "frmEMSS422.frx":18C4
            FormatStyle(4)  =   "frmEMSS422.frx":1974
            FormatStyle(5)  =   "frmEMSS422.frx":1A28
            FormatStyle(6)  =   "frmEMSS422.frx":1B00
            ImageCount      =   0
            PrinterProperties=   "frmEMSS422.frx":1BB8
         End
      End
      Begin VB.CommandButton cmdDate21 
         Height          =   315
         Left            =   6360
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   3150
         Width           =   365
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ค่าใช้จ่ายจริง"
         Height          =   1455
         Left            =   3540
         TabIndex        =   94
         Top             =   3720
         Width           =   1815
         Begin EMS.SmartTextBox txtEstimate_part_real 
            Height          =   315
            Left            =   120
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   420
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
         Begin EMS.SmartTextBox txtEstimate_effort_real 
            Height          =   315
            Left            =   120
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   1020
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
         Begin VB.Label Label13 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าอะไหล่และวัสดุ"
            Height          =   255
            Left            =   120
            TabIndex        =   96
            Top             =   180
            Width           =   1215
         End
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าแรง"
            Height          =   255
            Left            =   120
            TabIndex        =   95
            Top             =   780
            Width           =   1215
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E8EFE0&
         Caption         =   "หัวหน้าหน่วยซ่อม"
         Height          =   1455
         Left            =   5400
         TabIndex        =   78
         Top             =   3720
         Width           =   3015
         Begin VB.CommandButton cmdBoss_date 
            Height          =   315
            Left            =   2140
            Style           =   1  'Graphical
            TabIndex        =   52
            Top             =   1050
            Width           =   365
         End
         Begin EMS.SmartTextBox txtBoss_position 
            Height          =   315
            Left            =   860
            TabIndex        =   50
            Top             =   690
            Width           =   1960
            _ExtentX        =   3466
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
         Begin MSMask.MaskEdBox mskBoss_date 
            Height          =   315
            Left            =   860
            TabIndex        =   51
            Top             =   1050
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboBoss_name 
            Height          =   315
            Left            =   240
            TabIndex        =   49
            Top             =   300
            Width           =   2625
            _ExtentX        =   4630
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
         Begin VB.Label lblDate22 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   195
            Left            =   465
            TabIndex        =   80
            Top             =   1110
            Width           =   315
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   180
            TabIndex        =   79
            Top             =   750
            Width           =   600
         End
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   465
         Left            =   5100
         TabIndex        =   44
         Top             =   2610
         Width           =   6435
         _ExtentX        =   8916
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
      Begin MSMask.MaskEdBox mskEnd_date 
         Height          =   315
         Left            =   5100
         TabIndex        =   45
         Top             =   3150
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Frame fraCloseJob 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้ควบคุมการซ่อม หรือ หน.ฝ่ายเครื่องกล"
         ForeColor       =   &H00FF0000&
         Height          =   1665
         Left            =   8460
         TabIndex        =   75
         Top             =   3510
         Width           =   3075
         Begin VB.CommandButton cmdClose_date_Y 
            Height          =   315
            Left            =   2240
            Style           =   1  'Graphical
            TabIndex        =   62
            Top             =   1080
            Visible         =   0   'False
            Width           =   365
         End
         Begin MSMask.MaskEdBox mskDate_close_Y 
            Height          =   315
            Left            =   920
            TabIndex        =   61
            Top             =   1080
            Visible         =   0   'False
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtClose_position_Y 
            Height          =   315
            Left            =   920
            TabIndex        =   113
            Top             =   720
            Width           =   1960
            _ExtentX        =   3466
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
         Begin EMS.ComboSelect cboClose_name_Y 
            Height          =   315
            Left            =   180
            TabIndex        =   112
            Top             =   360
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
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   210
            TabIndex        =   77
            Top             =   780
            Width           =   600
         End
         Begin VB.Label lblDate23 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   495
            TabIndex        =   76
            Top             =   1140
            Visible         =   0   'False
            Width           =   315
         End
      End
      Begin VB.Frame fraCancelJob 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อุปสรรค"
         ForeColor       =   &H00FF0000&
         Height          =   1665
         Left            =   8460
         TabIndex        =   108
         Top             =   3510
         Visible         =   0   'False
         Width           =   3075
         Begin VB.CommandButton cmdClose_date_N 
            Height          =   300
            Left            =   2040
            Style           =   1  'Graphical
            TabIndex        =   60
            Top             =   1320
            Visible         =   0   'False
            Width           =   330
         End
         Begin EMS.SmartTextBox txtObstacle 
            Height          =   315
            Left            =   240
            TabIndex        =   56
            Top             =   240
            Width           =   2685
            _ExtentX        =   4736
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
         Begin MSMask.MaskEdBox mskDate_close_N 
            Height          =   300
            Left            =   750
            TabIndex        =   59
            Top             =   1320
            Visible         =   0   'False
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtClose_position_N 
            Height          =   315
            Left            =   750
            TabIndex        =   58
            Top             =   960
            Width           =   1695
            _ExtentX        =   2990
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
         Begin EMS.ComboSelect cboClose_name_N 
            Height          =   315
            Left            =   750
            TabIndex        =   57
            Top             =   600
            Width           =   2175
            _ExtentX        =   3836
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
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   111
            Top             =   990
            Width           =   600
         End
         Begin VB.Label Label17 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   90
            TabIndex        =   107
            Top             =   1350
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงนาม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   109
            Top             =   630
            Width           =   465
         End
      End
      Begin VB.Label lblDate21 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "แล้วเสร็จ"
         Height          =   195
         Left            =   4410
         TabIndex        =   98
         Top             =   3210
         Width           =   645
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   315
         Left            =   4380
         TabIndex        =   81
         Top             =   2610
         Width           =   735
      End
      Begin VB.Shape shpFra2 
         Height          =   5595
         Left            =   0
         Top             =   6000
         Width           =   11655
      End
   End
   Begin VB.Frame fra1 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   5595
      Left            =   60
      TabIndex        =   73
      Top             =   960
      Width           =   11595
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10440
         TabIndex        =   32
         Top             =   5220
         Width           =   1100
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   9300
         TabIndex        =   31
         Top             =   5220
         Width           =   1100
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   300
         Left            =   2400
         TabIndex        =   28
         Top             =   5220
         Width           =   1100
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   1260
         TabIndex        =   27
         Top             =   5220
         Width           =   1100
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   300
         Left            =   120
         TabIndex        =   26
         Top             =   5220
         Width           =   1100
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   300
         Left            =   4680
         TabIndex        =   30
         Top             =   5220
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   3540
         TabIndex        =   29
         Top             =   5220
         Width           =   1100
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ประมาณการซ่อม"
         Height          =   1935
         Left            =   9720
         TabIndex        =   91
         Top             =   2820
         Width           =   1815
         Begin EMS.SmartTextBox txtEstimate_part_price 
            Height          =   315
            Left            =   120
            TabIndex        =   20
            Top             =   480
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtEstimate_effort_price 
            Height          =   315
            Left            =   120
            TabIndex        =   21
            Top             =   1200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าแรง"
            Height          =   255
            Left            =   120
            TabIndex        =   93
            Top             =   960
            Width           =   1215
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าอะไหล่และวัสดุ"
            Height          =   255
            Left            =   150
            TabIndex        =   92
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   11100
         Style           =   1  'Graphical
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   480
         Width           =   300
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Height          =   4695
         Left            =   180
         TabIndex        =   74
         Top             =   60
         Width           =   9495
         Begin GridEX20.GridEX grdData1 
            Height          =   3135
            Left            =   720
            TabIndex        =   8
            Top             =   180
            Width           =   7935
            _ExtentX        =   13996
            _ExtentY        =   5530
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
            ColumnsCount    =   4
            Column(1)       =   "frmEMSS422.frx":1D90
            Column(2)       =   "frmEMSS422.frx":1EB4
            Column(3)       =   "frmEMSS422.frx":1FCC
            Column(4)       =   "frmEMSS422.frx":20C4
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS422.frx":21C8
            FormatStyle(2)  =   "frmEMSS422.frx":22A8
            FormatStyle(3)  =   "frmEMSS422.frx":2404
            FormatStyle(4)  =   "frmEMSS422.frx":24B4
            FormatStyle(5)  =   "frmEMSS422.frx":2568
            FormatStyle(6)  =   "frmEMSS422.frx":2640
            ImageCount      =   0
            PrinterProperties=   "frmEMSS422.frx":26F8
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00E8EFE0&
            Height          =   1335
            Left            =   720
            TabIndex        =   86
            Top             =   3300
            Width           =   7935
            Begin VB.ComboBox cboService_code 
               Height          =   315
               ItemData        =   "frmEMSS422.frx":28D0
               Left            =   1200
               List            =   "frmEMSS422.frx":28D2
               TabIndex        =   13
               Top             =   960
               Width           =   735
            End
            Begin VB.CommandButton cmdAdd_eq 
               Caption         =   "เพิ่มรายการ"
               Height          =   300
               Left            =   6660
               TabIndex        =   14
               Top             =   240
               Width           =   1215
            End
            Begin VB.CommandButton cmdEdit_eq 
               Caption         =   "แก้ไขรายการ"
               Height          =   300
               Left            =   6660
               TabIndex        =   15
               Top             =   600
               Width           =   1215
            End
            Begin VB.CommandButton cmdDel_eq 
               Caption         =   "ลบรายการ"
               Height          =   300
               Left            =   6660
               TabIndex        =   16
               Top             =   960
               Width           =   1215
            End
            Begin VB.CommandButton cmdSysCode 
               Caption         =   "..."
               Height          =   300
               Left            =   2340
               TabIndex        =   11
               TabStop         =   0   'False
               Top             =   600
               Width           =   300
            End
            Begin EMS.SmartTextBox txtRepair_desc 
               Height          =   315
               Left            =   1200
               TabIndex        =   9
               Top             =   240
               Width           =   5415
               _ExtentX        =   9551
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
            Begin EMS.SmartTextBox txtSysCode 
               Height          =   315
               Left            =   1200
               TabIndex        =   10
               Top             =   600
               Width           =   1095
               _ExtentX        =   1931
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
            Begin EMS.SmartTextBox txtSys_name 
               Height          =   315
               Left            =   2760
               TabIndex        =   12
               TabStop         =   0   'False
               Top             =   600
               Width           =   3855
               _ExtentX        =   6800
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
            Begin VB.Label Label37 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รายละเอียดฯ"
               ForeColor       =   &H00FF0000&
               Height          =   375
               Left            =   120
               TabIndex        =   89
               Top             =   240
               Width           =   1095
            End
            Begin VB.Label Label44 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสบริการ"
               Height          =   375
               Left            =   120
               TabIndex        =   88
               Top             =   960
               Width           =   1035
            End
            Begin VB.Label lblSysCode 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสระบบ"
               ForeColor       =   &H00FF0000&
               Height          =   375
               Left            =   120
               TabIndex        =   87
               Top             =   600
               Width           =   735
            End
         End
      End
      Begin EMS.SmartTextBox txtStart_meter 
         Height          =   315
         Left            =   9840
         TabIndex        =   19
         Top             =   1320
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   7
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
      Begin EMS.SmartTextBox txtCreate_user 
         Height          =   315
         Left            =   660
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   4860
         Width           =   1785
         _ExtentX        =   3149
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtCreate_date 
         Height          =   315
         Left            =   3300
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   4860
         Width           =   2190
         _ExtentX        =   3863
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtUpdate_user 
         Height          =   315
         Left            =   6420
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   4860
         Width           =   1875
         _ExtentX        =   3307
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtUpdate_date 
         Height          =   315
         Left            =   9360
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   4860
         Width           =   2160
         _ExtentX        =   3810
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox mskStart_date 
         Height          =   300
         Left            =   9840
         TabIndex        =   17
         Top             =   480
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Left            =   120
         TabIndex        =   104
         Top             =   4860
         Width           =   495
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2520
         TabIndex        =   103
         Top             =   4860
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8340
         TabIndex        =   102
         Top             =   4860
         Width           =   975
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   101
         Top             =   4860
         Width           =   735
      End
      Begin VB.Label Label15 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "มิเตอร์เมื่อเข้าซ่อม"
         Height          =   255
         Left            =   9840
         TabIndex        =   97
         Top             =   1080
         Width           =   1395
      End
      Begin VB.Label lblDate1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เริ่มงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   9840
         TabIndex        =   90
         Top             =   240
         Width           =   1215
      End
      Begin VB.Shape shpFra1 
         Height          =   5595
         Left            =   0
         Top             =   6000
         Width           =   11655
      End
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ยี่ห้อ"
      Height          =   195
      Left            =   2040
      TabIndex        =   72
      Top             =   0
      Width           =   300
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "รุ่น"
      Height          =   195
      Left            =   3300
      TabIndex        =   71
      Top             =   0
      Width           =   210
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เลขที่พ.4-05"
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   9800
      TabIndex        =   69
      Top             =   0
      Width           =   840
   End
   Begin VB.Label lblP601 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เลขที่พ.6-01"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   4540
      TabIndex        =   68
      Top             =   0
      Width           =   825
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "หมายเลขเครื่องจักรกล"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   60
      TabIndex        =   67
      Top             =   0
      Width           =   1560
   End
End
Attribute VB_Name = "frmEMSS422"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS422"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "ใบสั่งงานและบันทึกการซ่อม"

Private Const CONST_EQ_SYSTEM_LEVEL_MAIN = "1"
Private Const BLACK_COLOR = &H0
Private Const BLUE_COLOR = &HFF0000

Private MainMode As Enum_ScrMode
Private EquipMode As Enum_ScrMode
Private EngineerMode As Enum_ScrMode

Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"

Private Const CONST_OUT_FULL_HOUR = "0"
Private Const CONST_OUT_HALF_HOUR = "5"

Private Const CONST_IN_FULL_HOUR = "0"
Private Const CONST_IN_HALF_HOUR = "30"

Private Const CONST_REPAIR_COL_COUNT = 7
Private Const CONST_REPAIR_NUMBER = 0
Private Const CONST_REPAIR_DESC = 1
Private Const CONST_REPAIR_EQ_SYSTEM_CODE = 2
Private Const CONST_REPAIR_SERVICE_CODE = 3
Private Const CONST_REPAIR_ORDER_D_ID = 4
Private Const CONST_REPAIR_EQ_SYSTEM_ID = 5
Private Const CONST_REPAIR_EQ_SYSTEM_NAME = 6

Private Const CONST_P104_COL_COUNT = 5
Private Const CONST_P104_PART_DOC_NO = 0
Private Const CONST_P104_PART_DOC_STATUS_DESC = 1
Private Const CONST_P104_PART_DOC_STATUS = 2
Private Const CONST_P104_PART_REQ_ID = 3
Private Const CONST_PART_REQ_DESC = 4

Private Const CONST_SERVICE_PRIVATE_COL_COUNT = 3
Private Const CONST_SERVICE_PRIVATE_DOC_NO = 0
Private Const CONST_SERVICE_PRIVATE_DOC_STATUS = 1
Private Const CONST_SERVICE_PRIVATE_ID = 2

Private Const CONST_SALARY_COL_COUNT = 8
Private Const CONST_SALARY_NUMBER = 0
Private Const CONST_SALARY_NAME = 1
Private Const CONST_SALARY_CARD_ID = 2
Private Const CONST_SALARY_MAN_HOUR = 3
Private Const CONST_SALARY_UNIT_COST = 4
Private Const CONST_SALARY_ENGINEER_ID = 5
Private Const CONST_SALARY_FIRSTNAME = 6
Private Const CONST_SALARY_LASTNAME = 7

Private mCArray1 As CGrdArray
Private mCArray2 As CGrdArray
Private mCArray3 As CGrdArray
Private mCArray4 As CGrdArray

Private mCGridEx1 As CGridEX
Private mCGridEx2 As CGridEX
Private mCGridEx3 As CGridEX
Private mCGridEx4 As CGridEX

Private mREPAIR_ORDER_ID As String
Private mDOC_NO As String
Private mRepair_req_id_old As String
Private mRepair_req_id_new As String
Private mRepair_order_d_id As String
Private mSP_ID As String
Private mSP_DESC As String
Private mDOH_ID As String
Private mEQ_MAKE_CODE As String
Private mEQ_MODEL_CODE As String
Private mOrg_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mActual_part_price As String
Private mActual_effort_price As String
Private mEngineer_id As String
Private mEq_system_id As String
Private mFirstName As String
Private mLastName As String
Private mGetRepairOrderOption As String
Private mRepairReqDocStatus As String
Private mApproveDate As String

Private REPAIR_BOSS_NAME As String
Private REPAIR_BOSS_POSITION As String
Private CLOSE_NAME As String
Private CLOSE_POSITION As String
Private mWarning As Boolean
Private bFromMenu As Boolean

Public Property Let SetRepairOrderID(pData As String)
   mREPAIR_ORDER_ID = pData
End Property

Public Property Let SetIsWarning(pData As Boolean)
   mWarning = pData
End Property

Public Property Let SetFromMenu(pData As Boolean)
   bFromMenu = pData
End Property

Private Sub chkClose_Click()
   On Error GoTo ErrHandle
   
   optObstacle_Y.value = True
   optObstacle_N.value = False
   
   If chkClose.value = 1 Then
      If optObstacle_Y.value = True Then
         fraCloseJob.Visible = True
         fraCancelJob.Visible = False
      Else
         fraCloseJob.Visible = False
         fraCancelJob.Visible = True
      End If
      
      optObstacle_Y.Visible = True
      optObstacle_N.Visible = True
      lblDate23.Visible = True
      Label17.Visible = True
      mskDate_close_Y.Visible = True
      mskDate_close_N.Visible = True
      cmdClose_date_Y.Visible = True
      cmdClose_date_N.Visible = True
      Call SetColor(True)
      
      Frame4.ForeColor = CONST_TEXT_BLUE
      lblPersonalID.ForeColor = CONST_TEXT_BLUE
      Label11.ForeColor = CONST_TEXT_BLUE
      Label5.ForeColor = CONST_TEXT_BLUE
      Label10.ForeColor = CONST_TEXT_BLUE
   Else
   
      lblDate23.Visible = False
      Label17.Visible = False
      mskDate_close_Y.Visible = False
      mskDate_close_N.Visible = False
      cmdClose_date_Y.Visible = False
      cmdClose_date_N.Visible = False
      
      optObstacle_Y.Visible = False
      optObstacle_N.Visible = False
      
      fraCancelJob.Visible = True
      fraCloseJob.Visible = True
      
      Call SetColor(False)
      
      Frame4.ForeColor = CONST_TEXT_BLACK
      lblPersonalID.ForeColor = CONST_TEXT_BLACK
      Label11.ForeColor = CONST_TEXT_BLACK
      Label5.ForeColor = CONST_TEXT_BLACK
      Label10.ForeColor = CONST_TEXT_BLACK
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate1_Click()
On Error GoTo ErrHandle

    mskStart_date.Text = GetCalendarDate(mskStart_date.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_detail2_Click()
On Error GoTo ErrHandle

   EngineerMode = Add
   cmdPersonalID.Enabled = True
   
   Call ClearDataEngineer_Detail
   Call Case_AddDataEngineer
   Call SetTextEngineer(True)
   grdData4.Enabled = False
   mLock.UnlockUI
   If mskPersonalID.Enabled Then mskPersonalID.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_detail2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Eq_Click()
On Error GoTo ErrHandle

   EquipMode = Add
   Call ClearDataRepair_Detail
   Call Case_AddDataRepair
   Call SetTextRepair(True)
   cmdSysCode.Enabled = True
   grdData1.Enabled = False
   mLock.UnlockUI
   If txtRepair_desc.Enabled Then txtRepair_desc.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Eq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearDataRepair_Detail()
On Error GoTo ErrHandle

   txtRepair_desc.Text = ""
   txtSysCode.Text = ""
   txtSys_name.Text = ""
   cboService_code.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataRepair_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearDataRepair_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddDataRepair()
On Error GoTo ErrHandle

   cmdAdd_eq.Enabled = False
   cmdEdit_eq.Enabled = True
   cmdDel_eq.Enabled = True
   'cmdEdit_eq.Caption = "ตกลง"
   'cmdDel_eq.Caption = "ยกเลิก"
   cmdEdit_eq.Caption = "บันทึกรายการ"
   cmdDel_eq.Caption = "ยกเลิกรายการ"
   
'   cmdSave.Enabled = False
'   cmdCancel.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataRepair")
   err.Raise gErrhandler.LastErrNo, "Case_AddDataRepair", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddDataEngineer()
On Error GoTo ErrHandle

   cmdAdd_detail2.Enabled = False
   cmdEdit_detail2.Enabled = True
   cmdDel_detail2.Enabled = True
   'cmdEdit_detail2.Caption = "ตกลง"
   'cmdDel_detail2.Caption = "ยกเลิก"
   cmdEdit_detail2.Caption = "บันทึกรายการ"
   cmdDel_detail2.Caption = "ยกเลิกรายการ"
'   cmdSave2.Enabled = False
'   cmdCancel2.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataEngineer")
   err.Raise gErrhandler.LastErrNo, "Case_AddDataEngineer", gErrhandler.LastErrMsg
End Sub

Private Sub cmdBoss_date_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskBoss_date)
   With mskBoss_date
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBoss_date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_date_N_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_close_N)
   With mskDate_close_N
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_date_N_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_date_Y_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_close_Y)
   With mskDate_close_Y
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_date_Y_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskStart_date)
   With mskStart_date
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate21_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskEnd_date)
   With mskEnd_date
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate21_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDel_detail2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim iRow As Long

   '************** Mode add **********
   If EngineerMode = Add Then
      cmdEdit_detail2.Caption = "แก้ไขรายการ"
      cmdDel_detail2.Caption = "ลบรายการ"
      cmdSave2.Enabled = True
      cmdCancel2.Enabled = True
      Call ClearDataEngineer_Detail
      Call FillDataGrdData4
      cmdPersonalID.Enabled = False
      EngineerMode = Initial
      mLock.UnlockUI
      If mskPersonalID.Enabled Then mskPersonalID.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   '************** Mode Delete **********
   If grdData4.row > 0 Then
      If mCArray4.ItemCount > 0 Then
         iRow = grdData4.row
         If MsgBox(GetMsg(Delete_Data_Confirm, "ผู้ซ่อม"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
            mCArray4.Remove grdData4.RowIndex(grdData4.row)
            Call ListOrderSeqEngineer
            mCGridEx4.Rebind
            cmdPersonalID.Enabled = False
            If grdData4.ItemCount > 0 Then
               grdData4.row = iRow
            End If
            Call SetEngineer(False)
            Call FillDataGrdData4
      End If
   End If

BEFORE_EXIT:
   grdData4.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_detail2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDel_Eq_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim iRow As Long

   '************** Mode add **********
   If EquipMode = Add Then
      cmdEdit_eq.Caption = "แก้ไขรายการ"
      cmdDel_eq.Caption = "ลบรายการ"
      cmdSave.Enabled = True
      cmdCancel.Enabled = True
      Call ClearDataRepair_Detail
      Call SetRepairMode
      Call FillDataGrdData1
      If grdData1.ItemCount > 0 Then
         cmdSysCode.Enabled = True
      Else
         cmdSysCode.Enabled = False
      End If
      EquipMode = Initial
      mLock.UnlockUI
      If txtRepair_desc.Enabled Then txtRepair_desc.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   '************** Mode Delete **********
   If grdData1.row > 0 Then
      If mCArray1.ItemCount > 0 Then
         iRow = grdData1.row
         If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดของงานที่ทำ"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
            mCArray1.Remove grdData1.RowIndex(grdData1.row)
            Call ListOrderSeq
            mCGridEx1.Rebind
            cmdSysCode.Enabled = False
            If grdData1.ItemCount > 0 Then
               grdData1.row = iRow
            End If
            Call SetRepairMode
            Call FillDataGrdData1
      End If
   End If

BEFORE_EXIT:
   grdData1.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_Eq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListOrderSeq()
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To mCArray1.ItemCount
      mCArray1.data(i, CONST_REPAIR_NUMBER) = i
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub ListOrderSeqEngineer()
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To mCArray4.ItemCount
      mCArray4.data(i, CONST_SALARY_NUMBER) = i
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeqEngineer")
   err.Raise gErrhandler.LastErrNo, "ListOrderSeqEngineer", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบสั่งงานและบันทึกการซ่อม"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteRepair Then GoTo BEFORE_EXIT
   MainMode = Initial
   Call SetMainMode(MainMode)
   cboService_code.Clear
   txtP405.Text = ""
   mLock.UnlockUI
   If txtP405.Enabled Then txtP405.SetFocus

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

Private Function DeleteRepair() As Boolean
On Error GoTo ErrHandle
Dim mServiceName As String
Dim lngSin As Long
Dim lngSout As Long

   DeleteRepair = False
   
   mServiceName = "E4_DelRepairOrder"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskStart_date.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_detail2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   '************** Mode add **********
   If EngineerMode = Add Then
      If Not Validate_EngineerDetail Then GoTo BEFORE_EXIT
      Call Add_Data_To_GridEngineer(True)
      cmdPersonalID.Enabled = True
      Call ClearDataEngineer_Detail
      mLock.UnlockUI
      If mskPersonalID.Enabled Then mskPersonalID.SetFocus
      GoTo BEFORE_EXIT
   End If

   '************** Mode Edit **********
   If Not Validate_EngineerDetail Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridEngineer(False)
   cmdPersonalID.Enabled = False

BEFORE_EXIT:
   grdData1.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_detail2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Eq_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   '************** Mode add **********
   If EquipMode = Add Then
      If Not Validate_RepairDetail Then GoTo BEFORE_EXIT
      Call Add_Data_To_GridRepair(True)
      grdData1.Enabled = False
      cmdSysCode.Enabled = True
      Call ClearDataRepair_Detail
      mLock.UnlockUI
      If txtRepair_desc.Enabled Then txtRepair_desc.SetFocus
      GoTo BEFORE_EXIT
   End If

   '************** Mode Edit **********
   If Not Validate_RepairDetail Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridRepair(False)
   grdData1.Enabled = True
   cmdSysCode.Enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Eq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_RepairDetail() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim intLenght As Integer
Dim target As Long
Dim i As Long

   Validate_RepairDetail = False
   target = grdData1.row
   
   If Not Validate_Repair_Eq Then
      GoTo BEFORE_EXIT
   End If
   
   If EquipMode = Add Then
      If mCArray1.FindItem(CONST_REPAIR_DESC, Trim$(txtRepair_desc.Text)) <> 0 Then
         If mCArray1.FindItem(CONST_REPAIR_EQ_SYSTEM_CODE, Trim$(txtSysCode.Text)) <> 0 Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, "รายละเอียด และ รหัสระบบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtRepair_desc.Enabled Then txtRepair_desc.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If EquipMode = Add Then
      For i = 0 To mCArray1.ItemCount
         If mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_CODE) = Trim$(txtSysCode.Text) And _
            mCArray1.data(i, CONST_REPAIR_DESC) = Trim$(txtRepair_desc.Text) Then
            MsgBox GetMsg(Duplicate_Data, "รายละเอียด และ รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtRepair_desc.Enabled Then
               txtRepair_desc.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      For i = 0 To mCArray1.ItemCount
         If i <> target Then
            If mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_CODE) = Trim$(txtSysCode.Text) And _
               mCArray1.data(i, CONST_REPAIR_DESC) = Trim$(txtRepair_desc.Text) Then
               MsgBox GetMsg(Duplicate_Data, "รายละเอียด และ รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtRepair_desc.Enabled Then
                  txtRepair_desc.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
   End If
   
   Validate_RepairDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_RepairDetail")
   err.Raise gErrhandler.LastErrNo, "Validate_RepairDetail", gErrhandler.LastErrMsg
End Function

Private Function Validate_EngineerDetail() As Boolean
On Error GoTo ErrHandle
Dim temp As String

   Validate_EngineerDetail = False

   If Not ValidateDataEngineer Then
      GoTo BEFORE_EXIT
   End If
   
   If EngineerMode = Add Then
      temp = Trim$(mskPersonalID.Text)
      If mCArray4.FindItem(CONST_SALARY_CARD_ID, temp) <> 0 Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "รหัสประจำตัว"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call CtrlSetFocus(mskPersonalID)
         GoTo BEFORE_EXIT
      End If
   Else
      temp = mCArray4.FindItem(CONST_SALARY_CARD_ID, Trim$(mskPersonalID.Text))
      If temp <> 0 And temp <> grdData4.row Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "รหัสประจำตัว"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call CtrlSetFocus(mskPersonalID)
         GoTo BEFORE_EXIT
      End If
   End If

   Validate_EngineerDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EngineerDetail")
   err.Raise gErrhandler.LastErrNo, "Validate_EngineerDetail", gErrhandler.LastErrMsg
End Function

Private Function Validate_Repair_Eq() As Boolean
On Error GoTo ErrHandle

   Validate_Repair_Eq = False
   
   If Len(txtRepair_desc.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รายละเอียด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtRepair_desc.Enabled Then
         txtRepair_desc.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Len(txtSysCode.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtSysCode.Enabled Then
         txtSysCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(mEq_system_id) = 0 Then
      MsgBox GetMsg(Invalid_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtSysCode.Enabled Then
         txtSysCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboService_code.Text)) > 0 Then
      If ListIndexID(cboService_code) = -1 Then
         MsgBox GetMsg(Invalid_Data, "รหัสบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboService_code.Enabled Then
            cboService_code.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
   End If
   
   Validate_Repair_Eq = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Repair_Eq")
   err.Raise gErrhandler.LastErrNo, "Validate_Repair_Eq", gErrhandler.LastErrMsg
End Function

Private Function ValidateDataEngineer() As Boolean
On Error GoTo ErrHandle
Dim chkTime As Boolean

   ValidateDataEngineer = False
   chkTime = False
   
   If mskPersonalID.Text = gConstCardIDFormat Then
      MsgBox GetMsg(Missing_Data, "รหัสประจำตัว"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskPersonalID.Enabled Then
         mskPersonalID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If InStr(mskPersonalID.Text, "_") > 0 Then
      MsgBox GetMsg(Invalid_Data, "รหัสประจำตัว"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskPersonalID.Enabled Then
         mskPersonalID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtName.Text) = 0 Then
      MsgBox GetMsg(Invalid_Data, "รหัสประจำตัว"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskPersonalID.Enabled Then
         mskPersonalID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtHour.Text) = 0 Then
      txtHour.Text = "0"
   Else
      chkTime = True
   End If
   
   If Len(Trim$(cboMin.Text)) > 0 Then
      If ListIndexID(cboMin) = -1 Then
         MsgBox GetMsg(Invalid_Data, "เวลาทำงาน(นาที)"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboMin.Enabled Then
            cboMin.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      chkTime = True
   Else
      cboMin.Text = "0"
   End If
   
   If txtHour.Text = "0" And cboMin.Text = "0" Then
      MsgBox GetMsg(Invalid_Data, "เวลาทำงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboMin.Enabled Then
         cboMin.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If chkTime = False Then
      MsgBox GetMsg(Missing_Data, "เวลาทำงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtHour.Enabled Then
         txtHour.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   ValidateDataEngineer = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataEngineer")
   err.Raise gErrhandler.LastErrNo, "ValidateDataEngineer", gErrhandler.LastErrMsg
End Function

Private Sub Add_Data_To_GridRepair(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_REPAIR_COL_COUNT) As String

   pData(CONST_REPAIR_EQ_SYSTEM_ID) = mEq_system_id
   pData(CONST_REPAIR_DESC) = Trim$(txtRepair_desc.Text)
   pData(CONST_REPAIR_EQ_SYSTEM_CODE) = Trim$(txtSysCode.Text)
   pData(CONST_REPAIR_EQ_SYSTEM_NAME) = Trim(txtSys_name.Text)
   pData(CONST_REPAIR_SERVICE_CODE) = Trim(cboService_code.Text)
   
   If blnAdd Then
      pData(CONST_REPAIR_NUMBER) = grdData1.ItemCount + 1
      mCArray1.Add pData
      mCGridEx1.Rebind
      grdData1.row = grdData1.ItemCount
   Else
      iRow = grdData1.row
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_DESC) = pData(CONST_REPAIR_DESC)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_ID) = pData(CONST_REPAIR_EQ_SYSTEM_ID)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_CODE) = pData(CONST_REPAIR_EQ_SYSTEM_CODE)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_NAME) = pData(CONST_REPAIR_EQ_SYSTEM_NAME)
      mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_SERVICE_CODE) = pData(CONST_REPAIR_SERVICE_CODE)
      mCGridEx1.RefreshRowIndex (grdData1.row)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridRepair")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridRepair", gErrhandler.LastErrMsg
End Sub

Private Sub Add_Data_To_GridEngineer(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim temp As String
Dim iRow As Long
Dim pData(CONST_SALARY_COL_COUNT) As String

   pData(CONST_SALARY_ENGINEER_ID) = mEngineer_id
   pData(CONST_SALARY_CARD_ID) = mskPersonalID.Text
   pData(CONST_SALARY_NAME) = txtName.Text
   pData(CONST_SALARY_FIRSTNAME) = mFirstName
   pData(CONST_SALARY_LASTNAME) = mLastName
   
   temp = cboMin.Text
   Select Case temp
   Case CONST_IN_FULL_HOUR
      pData(CONST_SALARY_MAN_HOUR) = Trim(txtHour.Text) & "." & CONST_OUT_FULL_HOUR
   Case CONST_IN_HALF_HOUR
      pData(CONST_SALARY_MAN_HOUR) = Trim(txtHour.Text) & "." & CONST_OUT_HALF_HOUR
   End Select
   
   If blnAdd Then
      pData(CONST_SALARY_NUMBER) = grdData4.ItemCount + 1
      mCArray4.Add pData
      mCGridEx4.Rebind
      grdData4.row = grdData4.ItemCount
   Else
      iRow = grdData4.row
      mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_NAME) = pData(CONST_SALARY_NAME)
      mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_CARD_ID) = pData(CONST_SALARY_CARD_ID)
      mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_MAN_HOUR) = pData(CONST_SALARY_MAN_HOUR)
      mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_UNIT_COST) = pData(CONST_SALARY_UNIT_COST)
      mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_ENGINEER_ID) = pData(CONST_SALARY_ENGINEER_ID)
      mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_FIRSTNAME) = pData(CONST_SALARY_FIRSTNAME)
      mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_LASTNAME) = pData(CONST_SALARY_LASTNAME)
      mCGridEx4.RefreshRowIndex (grdData4.row)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridEngineer")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridEngineer", gErrhandler.LastErrMsg
End Sub

Private Sub cmdP405_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectDOC Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP405_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOC() As Boolean
On Error GoTo ErrHandle

   SelectDOC = False
   frmEMSS422s.show vbModal
   If frmEMSS422s.Event_Select Then
      cboService_code.Clear
      mREPAIR_ORDER_ID = frmEMSS422s.REPAIR_ORDER_ID
      mDOC_NO = frmEMSS422s.REPAIR_ORDER_DOC_NO
      If Not GetMainData(CONST_SERVICE_OPTION_SEARCH) Then GoTo BEFORE_EXIT
         MainMode = Ready
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         Call SetRepairMode
         Call AddService_code
         Call FillDataGrdData1
         Call FillDataGrdData4
   Else
      mREPAIR_ORDER_ID = ""
   End If
   Unload frmEMSS422s
   SelectDOC = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOC")
   err.Raise gErrhandler.LastErrNo, "SelectDOC", gErrhandler.LastErrMsg
End Function

Private Sub FillDataGrdData1()
On Error GoTo ErrHandle

   If mCArray1.ItemCount > 0 Then
        mRepair_order_d_id = Trim$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_ORDER_D_ID))
        txtRepair_desc.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_DESC)
        txtSysCode.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_CODE)
        txtSys_name.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_NAME)
        mEq_system_id = Trim$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_EQ_SYSTEM_ID))
        cboService_code.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_SERVICE_CODE)
        If MainMode = Add Or MainMode = Edit Then
            If Len(Trim$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_REPAIR_ORDER_D_ID))) <> 0 Then
               If EquipMode = Add Then
                  cmdAdd_eq.Enabled = False
               Else
                  cmdAdd_eq.Enabled = True
               End If
                cmdDel_eq.Enabled = True
                cmdEdit_eq.Enabled = True
            End If
        End If
   Else
        Call ClearDataRepair_Detail
        If MainMode <> Initial Or MainMode <> Ready Then
            cmdAdd_eq.Enabled = True
            cmdDel_eq.Enabled = False
            cmdEdit_eq.Enabled = False
        End If

   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData1")
   err.Raise gErrhandler.LastErrNo, "FillDataGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub FillDataGrdData4()
On Error GoTo ErrHandle
Dim temp As String
Dim temp_hour As Long
Dim temp_min As String

   If mCArray4.ItemCount > 0 Then
      If grdData4.row > 0 Then
         mEngineer_id = Trim$(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_ENGINEER_ID))
         txtName.Text = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_NAME)
         temp = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_MAN_HOUR)
         temp_hour = Int(temp)
         txtHour.Text = temp_hour
         temp_min = Right$(temp, 1)
         Select Case temp_min
         Case CONST_OUT_FULL_HOUR
            cboMin.Text = CONST_IN_FULL_HOUR
         Case CONST_OUT_HALF_HOUR
            cboMin.Text = CONST_IN_HALF_HOUR
         End Select
         
         mFirstName = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_FIRSTNAME)
         mLastName = mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_LASTNAME)
         
         temp = Trim$(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_CARD_ID))
         If Len(temp) > 0 Then
            mskPersonalID.Text = temp
         Else
            mskPersonalID.Text = gConstCardIDFormat
         End If
         
         If cmdEdit2.Enabled = False Then
         temp = Trim$(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_SALARY_CARD_ID))
            If Len(temp) <> 0 Then
                cmdAdd_detail2.Enabled = True
                cmdDel_detail2.Enabled = True
                cmdEdit_detail2.Enabled = True
            End If
         End If
      End If
   Else
      Call ClearDataEngineer_Detail
      If cmdEdit2.Enabled = False Then
          cmdAdd_detail2.Enabled = True
          cmdDel_detail2.Enabled = False
          cmdEdit_detail2.Enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData4")
   err.Raise gErrhandler.LastErrNo, "FillDataGrdData4", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDataEngineer_Detail()
On Error GoTo ErrHandle

   mskPersonalID.Text = gConstCardIDFormat
   txtName.Text = ""
   txtHour.Text = ""
   cboMin.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataEngineer_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearDataEngineer_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdP601_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectP601 Then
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

Private Function SelectP601() As Boolean
On Error GoTo ErrHandle
   Dim temp As String
   Dim curRow As Long
   
   SelectP601 = False
   
'   frmEMSS421s.Doc_Status = gReqStatus.Approve
   frmEMSS421s.show vbModal
   If frmEMSS421s.gConfirm Then
      temp = frmEMSS421s.DOC_NO
      If Not GetDataP601(temp) Then
         mRepair_req_id_new = ""
         GoTo BEFORE_EXIT:
      End If
      
      Call AddService_code
      If mCArray1.ItemCount > 0 Then
         Call FillDataGrdData1
      End If
      
   Else
      mRepair_req_id_new = ""
   End If
   Unload frmEMSS421s
   
   SelectP601 = True

BEFORE_EXIT:
   Unload frmEMSS421s
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectP601")
   err.Raise gErrhandler.LastErrNo, "SelectP601", gErrhandler.LastErrMsg
End Function

Private Sub cmdPersonalID_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectEngineer Then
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

Private Function SelectEngineer() As Boolean
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS_305
   
   SelectEngineer = False
   
   Set frm = New frmEMSS_305
   frm.SetServiceOption = "1"
   frm.show vbModal
   If frm.gSelect Then
      mEngineer_id = frm.EngineerID
      mFirstName = frm.FIRSTNAME
      mLastName = frm.LASTNAME
      txtName.Text = mFirstName & "  " & mLastName
      mskPersonalID.Text = frm.CardID
   Else
      mEngineer_id = ""
      mFirstName = ""
      mLastName = ""
   End If
   Unload frm
   
   SelectEngineer = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectEngineer")
   err.Raise gErrhandler.LastErrNo, "SelectEngineer", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF402
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   
   Call clsReport.AddParam(mGetRepairOrderOption, "SERVICE_OPTION")
   Call clsReport.AddParam(Trim$(txtP405.Text), "DOC_NO")
   Call clsReport.AddParam(mREPAIR_ORDER_ID, "REPAIR_ORDER_ID")
   Call clsReport.AddParam(gUser.Org_Center, "ORG_CENTER")
   Call clsReport.AddParam(gUser.ORG_ID, "ORG_ID")
   Call clsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   
   
   
      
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
   If Not mLock.lockUI Then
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectDOC Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP405_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSysCode_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Sysytem_Code_Click")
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
   
   frmEMSS411s.EQ_SYSTEM_LEVEL = "0"
   frmEMSS411s.show vbModal
   strID = frmEMSS411s.EQ_ID
   strCode = frmEMSS411s.EQ_Code
   strName = frmEMSS411s.EQ_Name
   Unload frmEMSS411s
   If Len(strID) = 0 Or Len(strCode) = 0 Or Len(strName) = 0 Then
      GoTo BEFORE_EXIT:
   End If
   mEq_system_id = strID
   txtSysCode.Text = strCode
   txtSys_name.Text = strName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   'SmartTab1.DrawImage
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   MainMode = Add
   Call SetMainMode(MainMode)
   Call SetMode(Me, Add)
   Call SetRepairMode
   cboService_code.Clear
   
   Call GetLastRepOrderSign
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If MainMode = Edit Then
      txtP405.Text = mDOC_NO
      If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
         MainMode = Ready
         Call FillDataGrdData1
      Else
         MainMode = Initial
      End If
   Else
      MainMode = Initial
      txtP405.Text = ""
   End If
   Call SetRepairMode
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   
   If EquipMode = Add Then
      cmdEdit_eq.Caption = "แก้ไขรายการ"
      cmdDel_eq.Caption = "ลบรายการ"
   End If
   EquipMode = Initial
   Call SetRepairMode
   
   cmdSysCode.Enabled = False
   txtP405.SetFocus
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
   Call SetMode(Me, Edit)
   Call SetRepairMode
   grdData1.Enabled = True
   mRepair_req_id_old = mRepair_req_id_new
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

   If mWarning Then
      frmEMSS400.pFromMenu = bFromMenu
      Call Openform_Child(frmEMSS400)
   End If
   
   Unload Me
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If SaveAllData Then

      If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
         MainMode = Ready
         Call FillDataGrdData1
         Call FillDataGrdData4
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         cmdSysCode.Enabled = False

      End If
      If EquipMode = Add Then
         cmdEdit_eq.Caption = "แก้ไขรายการ"
         cmdDel_eq.Caption = "ลบรายการ"
      End If
      EquipMode = Initial
      Call SetRepairMode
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
   
   If Not VAlidateData Then
      GoTo BEFORE_EXIT:
   End If
   
   If MainMode = Add Then
      If Not InsertRepair Then
         GoTo BEFORE_EXIT:
      End If
   ElseIf MainMode = Edit Then
      If Not UpdateRepair Then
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

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle
Dim temp_code As String
Dim temp_sub As String

   If Len(Trim$(txtP405.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่ พ.4-05"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtP405.Enabled Then
         txtP405.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtP601.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่ พ.6-01"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtP601.Enabled Then
         txtP601.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If mskStart_date.Text = gConstMskDate Then
      MsgBox GetMsg(Missing_Data, "วันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskStart_date.Enabled Then
         mskStart_date.SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskStart_date.Text, True, , "วันที่เริ่มงาน") Then
         Me.Enabled = True
         If mskStart_date.Enabled And mskStart_date.Visible Then
            mskStart_date.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If DateCompare(mApproveDate, mskStart_date) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่เริ่มงาน", "วันที่เริ่มงานต้องไม่น้อยกว่าวันที่อนุมัติ พ.6-01 (" & mApproveDate & ")"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskStart_date.Enabled And mskStart_date.Visible Then
            mskStart_date.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
      
   If InStr(MskMachineID.Text, "_") > 0 Then
      MsgBox GetMsg(Invalid_Data, "เลขที่ พ.6-01"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtP601.Enabled Then
         txtP601.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   '*************ค่าอะไหล่และวัสดุ*************
   If Len(txtEstimate_part_price.Text) = 0 Then
      txtEstimate_part_price.Text = "0"
   End If
   
   If Val(txtEstimate_part_price.Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, "ค่าอะไหล่และวัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEstimate_part_price.Enabled Then
         txtEstimate_part_price.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Format$(txtEstimate_part_price.Text, "0.00")) > 17 Then
      MsgBox GetMsg(Invalid_Data, "ค่าอะไหล่และวัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEstimate_part_price.Enabled Then
         txtEstimate_part_price.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   '*************ค่าแรง*************
   If Len(txtEstimate_effort_price.Text) = 0 Then
      txtEstimate_effort_price.Text = "0"
   End If
   
   If Val(txtEstimate_effort_price.Text) < 0 Then
      MsgBox GetMsg(Invalid_Data, "ค่าแรง"), vbExclamation, MSG_TITLE_EXCLAMATION, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEstimate_effort_price.Enabled Then
         txtEstimate_effort_price.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Format$(txtEstimate_effort_price.Text, "0.00")) > 17 Then
      MsgBox GetMsg(Invalid_Data, "ค่าแรง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEstimate_effort_price.Enabled Then
         txtEstimate_effort_price.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mCArray1.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดของงานที่ทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdData1.Enabled Then grdData1.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   VAlidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function GetLastRepOrderSign() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim temp As String
   Dim blnEOF As Boolean


   GetLastRepOrderSign = False
   
   strServiceName = "E4_GetLastRepOrderSign"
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

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, False)
   
   REPAIR_BOSS_NAME = SASDGetValue(gSASc, lngSout, "REPAIR_BOSS_NAME")
   REPAIR_BOSS_POSITION = SASDGetValue(gSASc, lngSout, "REPAIR_BOSS_POSITION")
   CLOSE_NAME = SASDGetValue(gSASc, lngSout, "CLOSE_NAME")
   CLOSE_POSITION = SASDGetValue(gSASc, lngSout, "CLOSE_POSITION")

   GetLastRepOrderSign = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Function InsertRepair() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim rcode As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sServiceCode As String
Dim i As Long
Dim RowCount As Long

   InsertRepair = False
   
   pSASD = gSASc.SASDAlloc
   If Not GetLastRepOrderSign Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_NAME", REPAIR_BOSS_NAME) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_POSITION", REPAIR_BOSS_POSITION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", CLOSE_NAME) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "CLOSE_POSITION", CLOSE_POSITION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskStart_date.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskStart_date.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_ID", mRepair_req_id_new) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtP405.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mskStart_date.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "START_DATE", DateDMY2YMD(Trim$(mskStart_date.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "START_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "START_METER", Format_Number(txtStart_meter.Text, 0, False)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ESTIMATE_PART_PRICE", Format_Number(txtEstimate_part_price.Text, 2, False)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ESTIMATE_EFFORT_PRICE", Format_Number(txtEstimate_effort_price.Text, 2, False)) Then
      GoTo BEFORE_EXIT:
   End If
         
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
     If Len(Trim$(mCArray1.data(i, CONST_REPAIR_NUMBER))) <> 0 Then

         sEq_system_id = Trim$(mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_ID))
         sDesc = Trim$(mCArray1.data(i, CONST_REPAIR_DESC))
         sServiceCode = Trim$(mCArray1.data(i, CONST_REPAIR_SERVICE_CODE))
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", sEq_system_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "REPAIR_DESC", sDesc, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_CODE", sServiceCode, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_InsRepairOrder", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   mDOC_NO = Trim$(txtP405.Text)
   
   InsertRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertRepair")
   err.Raise gErrhandler.LastErrNo, "InsertRepair", gErrhandler.LastErrMsg
End Function

Private Function UpdateRepair() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim rcode As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim Doc_Status As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sServiceCode As String
Dim i As Long
Dim RowCount As Long

   UpdateRepair = False
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If

   If Not SASDAddVar(gSASc, pSASD, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mRepair_req_id_new = "" Then
      mRepair_req_id_new = mRepair_req_id_old
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_ID_NEW", mRepair_req_id_new) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_ID_OLD", mRepair_req_id_old) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskStart_date.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskStart_date.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtP405.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mskStart_date.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "START_DATE", DateDMY2YMD(Trim$(mskStart_date.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "START_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "START_METER", Format_Number(txtStart_meter.Text, 0, False)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ESTIMATE_PART_PRICE", Format_Number(txtEstimate_part_price.Text, 2, False)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ESTIMATE_EFFORT_PRICE", Format_Number(txtEstimate_effort_price.Text, 2, False)) Then
      GoTo BEFORE_EXIT:
   End If
   
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
     If Len(Trim$(mCArray1.data(i, CONST_REPAIR_NUMBER))) <> 0 Then

         sEq_system_id = Trim$(mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_ID))
         sDesc = Trim$(mCArray1.data(i, CONST_REPAIR_DESC))
         sServiceCode = Trim$(mCArray1.data(i, CONST_REPAIR_SERVICE_CODE))
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", sEq_system_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "REPAIR_DESC", sDesc, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_CODE", sServiceCode, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_UpdRepairOrder1", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mDOC_NO = Trim$(txtP405.Text)
   
   UpdateRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRepair")
   err.Raise gErrhandler.LastErrNo, "UpdateRepair", gErrhandler.LastErrMsg
End Function

Private Function UpdateRepair2() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim rcode As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim Doc_Status As String
Dim sEngineer_id As String
Dim sCard_id As String
Dim sFirstName As String
Dim sLastName As String
Dim sManHour As String
Dim i As Long
Dim RowCount As Long
   
   UpdateRepair2 = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskStart_date.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mskEnd_date.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "END_DATE", DateDMY2YMD(Trim$(mskEnd_date.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "END_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_NAME", Trim$(cboBoss_name.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_POSITION", Trim$(txtBoss_position.Text)) Then
      GoTo BEFORE_EXIT:
   End If
'
   If mskBoss_date.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_DATE", DateDMY2YMD(Trim$(mskBoss_date.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_BOSS_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   
   If chkClose.value = 1 Then    '*******ปิดงาน
      If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", gReqStatus.Close) Then
         GoTo BEFORE_EXIT:
      End If
      If optObstacle_Y.value = True Then     '****** ให้บริการ
         If Not SASDAddVar(gSASc, pSASD, "FLAG_OBSTACLE", "N") Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboClose_name_Y.Text)) Then
            GoTo BEFORE_EXIT:
         End If
      
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_POSITION", Trim$(txtClose_position_Y.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         
         If mskDate_close_Y.Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", DateDMY2YMD(Trim$(mskDate_close_Y.Text))) Then
               GoTo BEFORE_EXIT:
            End If
         Else
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", "") Then
               GoTo BEFORE_EXIT:
            End If
         End If
      Else     '****** ไม่ให้บริการ
         If Not SASDAddVar(gSASc, pSASD, "FLAG_OBSTACLE", "Y") Then
            GoTo BEFORE_EXIT:
         End If
         If Not SASDAddVar(gSASc, pSASD, "OBSTACLE", Trim$(txtObstacle.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboClose_name_N.Text)) Then
            GoTo BEFORE_EXIT:
         End If
      
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_POSITION", Trim$(txtClose_position_N.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         
         If mskDate_close_N.Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", DateDMY2YMD(Trim$(mskDate_close_N.Text))) Then
               GoTo BEFORE_EXIT:
            End If
         Else
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", "") Then
               GoTo BEFORE_EXIT:
            End If
         End If
      End If
   Else     '********ยังไม่ปิดงาน
      If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", gReqStatus.Open) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboClose_name_Y.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "CLOSE_POSITION", Trim$(txtClose_position_Y.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "FLAG_OBSTACLE", "N") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "OBSTACLE", Trim$(txtObstacle.Text)) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray4.ItemCount
     If Len(Trim$(mCArray4.data(i, CONST_SALARY_NUMBER))) <> 0 Then

         sEngineer_id = Trim$(mCArray4.data(i, CONST_SALARY_ENGINEER_ID))
         sCard_id = Replace$(Trim$(mCArray4.data(i, CONST_SALARY_CARD_ID)), "-", "")
         
         sFirstName = Trim$(mCArray4.data(i, CONST_SALARY_NAME))
         If sFirstName <> "" Then
            sFirstName = Left(sFirstName, InStr(1, sFirstName, " ", vbTextCompare))
         End If
         
         sLastName = Trim$(mCArray4.data(i, CONST_SALARY_NAME))
         If sLastName <> "" Then
            sLastName = Right(sLastName, Len(sLastName) - InStr(1, sLastName, " ", vbTextCompare))
         End If
         sManHour = Trim$(mCArray4.data(i, CONST_SALARY_MAN_HOUR))
         If Not SASDAddVar_Array(gSASc, pSASD, "ENGINEER_ID", sEngineer_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "CARD_ID", sCard_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "FIRSTNAME", Trim(sFirstName), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "LASTNAME", Trim(sLastName), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "MAN_HOUR", sManHour, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_UpdRepairOrder2", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateRepair2 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRepair2")
   err.Raise gErrhandler.LastErrNo, "UpdateRepair2", gErrhandler.LastErrMsg
End Function


Private Sub Form_Load()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdP405.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdEdit2.tag = "EDIT-CLOSE"
   
   Call InitForm_Style(Me)

    'Me.Top = frmMain.imgLogo.Top + frmMain.imgLogo.Height
    'Me.left = 200
    fra2.Top = fra1.Top
    fra2.Left = fra1.Left
    shpFra1.Top = 0
    shpFra2.Top = 0
    
   SmartTab1.AddMenu ("รายละเอียดการซ่อม")
   SmartTab1.AddMenu ("รายละเอียดการปิดงานซ่อม")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachineID.Mask = gConstMachineMask9
      MskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      MskMachineID.Mask = gConstMachineMask8
      MskMachineID.Text = gConstMachineFormat8
   End If
   mskPersonalID.Mask = gConstCardIDMask
   mskPersonalID.Text = gConstCardIDFormat
   
   '*********InitGrid********
   Call InitGrdData1
   Call InitGrdData2
   Call InitGrdData3
   Call InitGrdData4
   
   '*********Set Button*******
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call SetRepairMode
   
   Call SetComboMin
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate21.Picture = LoadResPicture("CALENDAR", 0)
   cmdBoss_date.Picture = LoadResPicture("CALENDAR", 0)
   cmdClose_date_N.Picture = LoadResPicture("CALENDAR", 0)
   cmdClose_date_Y.Picture = LoadResPicture("CALENDAR", 0)
   cmdSysCode.Enabled = False
   
   txtName.Clone = gCboEngineer
   cboBoss_name.Clone = gCboOfficer
   cboClose_name_Y.Clone = gCboOfficer
   cboClose_name_N.Clone = gCboOfficer
   
   txtName.LockLevel = cbsFull
   cboBoss_name.LockLevel = cbsOffice
   cboClose_name_Y.LockLevel = cbsOffice
   cboClose_name_N.LockLevel = cbsOffice
   
      If mWarning = True Then
         If Not GetMainData(CONST_SERVICE_OPTION_SEARCH) Then GoTo BEFORE_EXIT
         MainMode = Ready
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         Call SetRepairMode
         Call AddService_code
         Call FillDataGrdData1
         Call FillDataGrdData4
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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
   Set frmEMSS422 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub grdData1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Call FillDataGrdData1
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "grdData1_RowColChange")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub grdData1_SelectionChange()
On Error GoTo ErrHandle

   Call FillDataGrdData1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData4_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call FillDataGrdData4

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData4_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskBoss_date_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskBoss_date)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBoss_date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_close_N_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskDate_close_N)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_close_N_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_close_Y_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskDate_close_Y)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_close_Y_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskEnd_date_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskEnd_date)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEnd_date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskPersonalID_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
'   txtName.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskPersonalID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskPersonalID_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskPersonalID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskPersonalID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskPersonalID_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim temp As String

   If KeyCode = vbKeyReturn Then
      temp = Replace(mskPersonalID.Text, "-", "")
      If Len(temp) = 13 Then
         If Not SearchEngineer(temp) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         MsgBox GetMsg(Invalid_Data, "รหัสประจำตัว"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskPersonalID.Enabled Then
            mskPersonalID.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP601_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SearchEngineer(strCardID As String) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String

   SearchEngineer = False
   
   strServiceName = "E3_SrhEngineer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = "1"
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CARD_ID", strCardID) Then
      GoTo BEFORE_EXIT
   End If
   
'   If Not SASDAddVar(gSASc, lngSin, "FIRSTNAME_LIKE", "N") Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, lngSin, "LASTNAME_LIKE", "N") Then
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
      
   mEngineer_id = Replace(SASDGetValue(gSASc, lngSout, "ENGINEER_ID"), "|", "")
   mskPersonalID.Text = FormatMask(Replace(SASDGetValue(gSASc, lngSout, "CARD_ID"), "|", ""), gConstCardIDMask)
   mFirstName = Replace(SASDGetValue(gSASc, lngSout, "FIRSTNAME"), "|", "")
   mLastName = Replace(SASDGetValue(gSASc, lngSout, "LASTNAME"), "|", "")
   txtName.Text = mFirstName & "  " & mLastName
   
   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   SearchEngineer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchEngineer")
   err.Raise gErrhandler.LastErrNo, "SearchEngineer", gErrhandler.LastErrMsg
End Function

Private Sub mskStart_date_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskStart_date)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskStart_date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optObstacle_N_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   fraCloseJob.Visible = False
   fraCancelJob.Visible = True
   
   lblDate21.ForeColor = CONST_TEXT_BLACK
   
   Frame4.ForeColor = CONST_TEXT_BLACK
   lblPersonalID.ForeColor = CONST_TEXT_BLACK
   Label11.ForeColor = CONST_TEXT_BLACK
   Label5.ForeColor = CONST_TEXT_BLACK
   Label10.ForeColor = CONST_TEXT_BLACK

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optObstacle_N_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optObstacle_Y_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   fraCloseJob.Visible = True
   fraCancelJob.Visible = False
   
   lblDate21.ForeColor = CONST_TEXT_BLUE
   
   Frame4.ForeColor = CONST_TEXT_BLUE
   lblPersonalID.ForeColor = CONST_TEXT_BLUE
   Label11.ForeColor = CONST_TEXT_BLUE
   Label5.ForeColor = CONST_TEXT_BLUE
   Label10.ForeColor = CONST_TEXT_BLUE

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optObstacle_Y_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If index = 0 Then
       fra1.Visible = True
       fra2.Visible = False
   ElseIf index = 1 Then
       fra1.Visible = False
       fra2.Visible = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function bSetUI2(enScrMode As Enum_ScrMode) As Boolean
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
         cmdEdit2.Visible = True
         cmdSave2.Visible = False
         cmdCancel2.Visible = False
         cmdExit.Visible = True
      Case Enum_ScrMode.Edit
         cmdEdit2.Enabled = False
         cmdSave2.Visible = True
         cmdCancel2.Visible = True
         cmdExit.Visible = False
   End Select
End Function

Private Sub cmdEdit2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   MainMode = Edit
   Call SetEdit2(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetEdit2(bEnabled As Boolean)
On Error GoTo ErrHandle
   Dim UI As control
   
   If bEnabled = True Then
      fraTab.Enabled = True
      cmdP405.Enabled = cBoolTag(cmdP405.tag)
      cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag)
      cmdExit.Enabled = True
      cmdExit.Visible = True
      cmdSave2.Visible = False
      cmdCancel2.Visible = False
      cmdDate21.Enabled = False
      cmdBoss_date.Enabled = False
      cmdClose_date_N.Enabled = False
      cmdClose_date_Y.Enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.name <> txtP405.name Then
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
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = False
            UI.TabStop = False
         End If
      Next
      Call SetEngineer(bEnabled)
      Call SetTextEngineer(False)
      txtP405.Locked = False
   Else
      fraTab.Enabled = False
      cmdP405.Enabled = False
      cmdEdit2.Enabled = False
      cmdExit.Enabled = False
      cmdExit.Visible = False
      cmdSave2.Enabled = True
      cmdSave2.Visible = True
      cmdCancel2.Enabled = True
      cmdCancel2.Visible = True
      cmdDate21.Enabled = True
      cmdBoss_date.Enabled = True
      cmdClose_date_N.Enabled = True
      cmdClose_date_Y.Enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.name = txtP405.name Then
               UI.Locked = True
               UI.TabStop = False
            ElseIf UI.name = txtP601.name Then
               UI.Locked = True
               UI.TabStop = False
            Else
               UI.Locked = False
               UI.TabStop = True
            End If
         ElseIf TypeOf UI Is MaskEdBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboBox Then
            UI.Locked = False
            UI.TabStop = True
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = True
            UI.TabStop = True
         End If
      Next
      Call SetTextEngineer(False)
      Call SetEngineer(bEnabled)
      txtHour.Locked = False
      cboMin.Locked = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEdit2")
   err.Raise gErrhandler.LastErrNo, "SetEdit2", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
      MainMode = Ready
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      Call SetRepairMode
      Call AddService_code
      Call FillDataGrdData1
      Call FillDataGrdData4
      Call SetEdit2(True)
      txtHour.Locked = True
      cboMin.Locked = True
   End If
   
   Call SetEngineer(True)
   cmdPersonalID.Enabled = False
   If EngineerMode = Add Then
      cmdEdit_detail2.Caption = "แก้ไขรายการ"
      cmdDel_detail2.Caption = "ลบรายการ"
   End If
   
   EngineerMode = Initial
      
   txtP405.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not Validate_Main2 Then
      GoTo BEFORE_EXIT:
   End If
   
   If UpdateRepair2 Then
      If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
         MainMode = Ready
         Call FillDataGrdData1
         Call FillDataGrdData4
         Call SetRepairMode
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         cmdSysCode.Enabled = False
         Call SetEdit2(True)
         txtHour.Locked = True
         cboMin.Locked = True
      Else
         Call SetEdit2(False)
      End If
   Else
      Call SetEdit2(False)
      mskPersonalID.Enabled = True
      cmdPersonalID.Enabled = True
      GoTo BEFORE_EXIT:
   End If
   
   cmdEdit_detail2.Caption = "แก้ไขรายการ"
   cmdDel_detail2.Caption = "ลบรายการ"
   Call SetEngineer(True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Main2() As Boolean
On Error GoTo ErrHandle

   Validate_Main2 = False
   
   If mREPAIR_ORDER_ID = "" Then
      MsgBox GetMsg(Missing_Data, "Id พ.4-05"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtP405.Enabled Then
         txtP405.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If chkClose.value = 1 Then    '******ปิดงาน
      If optObstacle_Y.value = True Then
         If mCArray4.ItemCount <= 0 Then
            MsgBox GetMsg(Missing_Data, "รายละเอียดผู้ซ่อมอย่างน้อย 1 รายการ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskPersonalID.Enabled Then
               mskPersonalID.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Not Validate_Date(mskEnd_date.Text, True, , "วันที่แล้วเสร็จ") Then
            Me.Enabled = True
            If mskEnd_date.Enabled And mskEnd_date.Visible Then
               mskEnd_date.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If DateCompare(mskStart_date.Text, mskEnd_date.Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่แล้วเสร็จ", " วันที่แล้วเสร็จต้องไม่น้อยกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskEnd_date.Enabled Then
               mskEnd_date.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      ElseIf optObstacle_N.value = True Then
         If Not Validate_Date(mskEnd_date.Text, False, , "วันที่แล้วเสร็จ") Then
            Me.Enabled = True
            If mskEnd_date.Enabled And mskEnd_date.Visible Then
               mskEnd_date.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mskEnd_date.Text <> gConstMskDate Then
            If DateCompare(mskStart_date.Text, mskEnd_date.Text) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่แล้วเสร็จ", " วันที่แล้วเสร็จต้องไม่น้อยกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskEnd_date.Enabled Then
                  mskEnd_date.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
      
      
      If Len(Trim$(cboBoss_name.Text)) = 0 Then    '******หัวหน้าหน่วยซ่อม
         MsgBox GetMsg(Missing_Data, "หัวหน้าหน่วยซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboBoss_name.Enabled Then
            cboBoss_name.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      If Len(Trim$(txtBoss_position.Text)) = 0 Then      '******ตำแหน่งหัวหน้าหน่วยซ่อม
         MsgBox GetMsg(Missing_Data, "ตำแหน่งหัวหน้าหน่วยซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtBoss_position.Enabled Then
            txtBoss_position.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      If Trim$(mskBoss_date.Text) = gConstMskDate Then   '******วันที่ลงชื่อหัวหน้าหน่วยซ่อม
         MsgBox GetMsg(Missing_Data, "วันที่หัวหน้าหน่วยซ่อมลงนาม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskBoss_date.Enabled Then
            mskBoss_date.SetFocus
         End If
         GoTo BEFORE_EXIT:
      Else
         If Not Validate_Date(mskBoss_date.Text, True, , "วันที่ลงชื่อหัวหน้าหน่วยซ่อม") Then
            Me.Enabled = True
            If mskBoss_date.Enabled And mskBoss_date.Visible Then
               mskBoss_date.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      If optObstacle_Y.value = True Then     '***** ซ่อม
         If Len(Trim$(cboClose_name_Y.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboClose_name_Y.Enabled Then
               cboClose_name_Y.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Len(Trim$(txtClose_position_Y.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtClose_position_Y.Enabled Then
               txtClose_position_Y.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Trim$(mskDate_close_Y.Text) = gConstMskDate Then
            MsgBox GetMsg(Missing_Data, "วันที่ปิดงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskDate_close_Y.Enabled Then
               mskDate_close_Y.SetFocus
            End If
            GoTo BEFORE_EXIT:
         Else
            If Not Validate_Date(mskDate_close_Y.Text, True, , "วันที่ปิดงาน") Then
               Me.Enabled = True
               If mskDate_close_Y.Enabled And mskDate_close_Y.Visible Then
                  mskDate_close_Y.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskStart_date, mskDate_close_Y) < 0 Then
               MsgBox GetMsg(No_Data_Match, "วันที่ปิดงาน", "วันที่ปิดงานต้องไม่น้อยกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate_close_Y.Enabled And mskDate_close_Y.Visible Then
                  mskDate_close_Y.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Else     '******ยกเลิกการซ่อม
         If Len(Trim$(txtObstacle.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "อุปสรรค"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtObstacle.Enabled Then
               txtObstacle.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Len(Trim$(cboClose_name_N.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboClose_name_N.Enabled Then
               cboClose_name_N.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Len(Trim$(txtClose_position_N.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtClose_position_N.Enabled Then
               txtClose_position_N.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Trim$(mskDate_close_N.Text) = gConstMskDate Then
            MsgBox GetMsg(Missing_Data, "วันที่ปิดงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskDate_close_N.Enabled Then
               mskDate_close_N.SetFocus
            End If
            GoTo BEFORE_EXIT:
         Else
            If Not Validate_Date(mskDate_close_N.Text, True, , "วันที่ปิดงาน") Then
               Me.Enabled = True
               If mskDate_close_N.Enabled And mskDate_close_N.Visible Then
                  mskDate_close_N.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskStart_date, mskDate_close_N) < 0 Then
               MsgBox GetMsg(No_Data_Match, "วันที่ปิดงาน", " วันที่ปิดงานต้องไม่น้อยกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate_close_N.Enabled And mskDate_close_N.Visible Then
                  mskDate_close_N.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   Else
      If mskEnd_date.Text <> gConstMskDate Then
         If Not Validate_Date(mskEnd_date.Text, True, , "วันที่แล้วเสร็จ") Then
            Me.Enabled = True
            If mskEnd_date.Enabled And mskEnd_date.Visible Then
               mskEnd_date.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If DateCompare(mskStart_date.Text, mskEnd_date.Text) < 0 Then
            MsgBox GetMsg(Invalid_Data, "วันที่แล้วเสร็จ", " วันที่แล้วเสร็จต้องไม่น้อยกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskEnd_date.Enabled Then
               mskEnd_date.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      If GetLenght(cboClose_name_Y.Text) > 0 Or GetLenght(txtClose_position_Y.Text) > 0 Then
         If GetLenght(cboClose_name_Y.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboClose_name_Y.Enabled Then
               cboClose_name_Y.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         If GetLenght(cboClose_name_Y.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboClose_name_Y.Enabled Then
               cboClose_name_Y.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   Validate_Main2 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Main2")
   err.Raise gErrhandler.LastErrNo, "Validate_Main2", gErrhandler.LastErrMsg
End Function

Private Function GetMainData(GetOption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim change_engine As String
Dim temp As String
Dim selFormatMask As String
Dim Rep_code As String
Dim Rep_name As String
Dim i As Long

   GetMainData = False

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

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   mGetRepairOrderOption = GetOption
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", GetOption) Then GoTo BEFORE_EXIT

   Select Case GetOption
   Case CONST_SERVICE_OPTION_ENTER
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtP405.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_SEARCH
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then GoTo BEFORE_EXIT
   End Select
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   
   If Not CallService(gSASc, "E4_GetRepairOrder", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
      'Output Data
      mREPAIR_ORDER_ID = gSASc.SASDGetValue(lngSout, "REPAIR_ORDER_ID")
      txtP601.Text = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_DOC_NO")
      mRepair_req_id_new = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_ID")
      mRepairReqDocStatus = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_DOC_STATUS")
      mApproveDate = ThaiDate(SASDGetValue(gSASc, lngSout, "REPAIR_REQ_APPROVE_DATE"))
      
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         selFormatMask = gConstMachineMask9
      Else ' นอกเงินทุน
         selFormatMask = gConstMachineMask8
      End If
      
      mDOH_ID = gSASc.SASDGetValue(lngSout, "DOH_ID")
      MskMachineID.Text = FormatMask(gSASc.SASDGetValue(lngSout, "DOH_NO"), selFormatMask)
      
      
      mEQ_MAKE_CODE = gSASc.SASDGetValue(lngSout, "EQ_MAKE_CODE")
      txtEq_make_name.Text = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
      mEQ_MODEL_CODE = gSASc.SASDGetValue(lngSout, "EQ_MODEL_CODE")
      txtEq_model_name.Text = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
      mSP_ID = gSASc.SASDGetValue(lngSout, "SP_ID")
      mSP_DESC = gSASc.SASDGetValue(lngSout, "SP_DESC")
      mOrg_ID = gSASc.SASDGetValue(lngSout, "ORG_ID")
      mORG_CODE_SCODE = gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE")
      mOrg_Name = gSASc.SASDGetValue(lngSout, "ORG_NAME")
      txtP405.Text = gSASc.SASDGetValue(lngSout, "REPAIR_ORDER_DOC_NO")
      
      temp = gSASc.SASDGetValue(lngSout, "START_DATE")
      If Len(temp) > 0 Then
         mskStart_date.Text = UserDateToThai(temp)
      Else
         mskStart_date.Text = gConstMskDate
      End If
      
      txtStart_meter.Text = Format_Number(gSASc.SASDGetValue(lngSout, "START_METER"), 0, True)
      txtEstimate_part_price.Text = Format_Number(gSASc.SASDGetValue(lngSout, "ESTIMATE_PART_PRICE"), 2, True)
      txtEstimate_effort_price.Text = Format_Number(gSASc.SASDGetValue(lngSout, "ESTIMATE_EFFORT_PRICE"), 2, True)
      txtCreate_user.Text = gSASc.SASDGetValue(lngSout, "CREATE_USER")
      txtCreate_date.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME"))
      txtUpdate_user.Text = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
      txtUpdate_date.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME"))
      txtRemark.Text = gSASc.SASDGetValue(lngSout, "REMARK")
      
      temp = gSASc.SASDGetValue(lngSout, "END_DATE")
      If Len(temp) > 0 Then
         mskEnd_date.Text = UserDateToThai(temp)
      Else
         mskEnd_date.Text = gConstMskDate
      End If
      
      cboBoss_name.Text = gSASc.SASDGetValue(lngSout, "REPAIR_BOSS_NAME")
      txtBoss_position.Text = gSASc.SASDGetValue(lngSout, "REPAIR_BOSS_POSITION")
      cboClose_name_N.Text = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
      txtClose_position_N.Text = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
      cboClose_name_Y.Text = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
      txtClose_position_Y.Text = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
      
      temp = gSASc.SASDGetValue(lngSout, "REPAIR_BOSS_DATE")
      If Len(temp) > 0 Then
         mskBoss_date.Text = UserDateToThai(temp)
      Else
         mskBoss_date.Text = gConstMskDate
      End If
      
      Select Case gSASc.SASDGetValue(lngSout, "DOC_STATUS")
      Case gReqStatus.Open    '*****ยังไม่ปิดงาน
         chkClose.value = 0
         
         Frame4.ForeColor = CONST_TEXT_BLACK
         lblPersonalID.ForeColor = CONST_TEXT_BLACK
         Label11.ForeColor = CONST_TEXT_BLACK
         Label5.ForeColor = CONST_TEXT_BLACK
         Label10.ForeColor = CONST_TEXT_BLACK
      Case gReqStatus.Close    '*****ปิดงาน
         chkClose.value = 1
         Select Case gSASc.SASDGetValue(lngSout, "FLAG_OBSTACLE")
         Case "N"
            optObstacle_Y.value = True
            fraCloseJob.Visible = True
            fraCancelJob.Visible = False
            
            txtClose_position_Y.Text = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
            cboClose_name_Y.Text = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
            cboClose_name_N.Text = ""
            txtClose_position_N.Text = ""
            temp = gSASc.SASDGetValue(lngSout, "CLOSE_DATE")
            If Len(temp) > 0 Then
               mskDate_close_Y.Text = UserDateToThai(temp)
            Else
               mskDate_close_Y.Text = gConstMskDate
            End If
            
            txtObstacle.Text = ""
            cboClose_name_N.Text = ""
            txtClose_position_N.Text = ""
            mskDate_close_N.Text = gConstMskDate

            Frame4.ForeColor = CONST_TEXT_BLUE
            lblPersonalID.ForeColor = CONST_TEXT_BLUE
            Label11.ForeColor = CONST_TEXT_BLUE
            Label5.ForeColor = CONST_TEXT_BLUE
            Label10.ForeColor = CONST_TEXT_BLUE

         Case "Y"
            optObstacle_N.value = True
            fraCloseJob.Visible = False
            fraCancelJob.Visible = True
            
            txtObstacle.Text = gSASc.SASDGetValue(lngSout, "OBSTACLE")
            cboClose_name_N.Text = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
            txtClose_position_N.Text = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
            cboClose_name_Y.Text = ""
            txtClose_position_Y.Text = ""
            temp = gSASc.SASDGetValue(lngSout, "CLOSE_DATE")
            If Len(temp) > 0 Then
               mskDate_close_N.Text = UserDateToThai(temp)
            Else
               mskDate_close_N.Text = gConstMskDate
            End If
            
            txtClose_position_Y.Text = ""
            cboClose_name_Y.Text = ""
            mskDate_close_Y.Text = gConstMskDate
            
            Frame4.ForeColor = CONST_TEXT_BLACK
            lblPersonalID.ForeColor = CONST_TEXT_BLACK
            Label11.ForeColor = CONST_TEXT_BLACK
            Label5.ForeColor = CONST_TEXT_BLACK
            Label10.ForeColor = CONST_TEXT_BLACK
            
         End Select
      End Select
      
      mActual_part_price = gSASc.SASDGetValue(lngSout, "ACTUAL_PART_PRICE")
      mActual_effort_price = gSASc.SASDGetValue(lngSout, "ACTUAL_EFFORT_PRICE")
      txtEstimate_part_real.Text = Format_Number(gSASc.SASDGetValue(lngSout, "ACTUAL_PART_PRICE"), 2, True)
      txtEstimate_effort_real.Text = Format_Number(gSASc.SASDGetValue(lngSout, "ACTUAL_EFFORT_PRICE"), 2, True)

      '***************GrdData1****************
      sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT_N")
      RowCount = Val(sData)

      ReDim pData(CONST_REPAIR_COL_COUNT - 1) As String

      For i = 0 To RowCount - 1
         pData(CONST_REPAIR_NUMBER) = i + 1
         pData(CONST_REPAIR_DESC) = gSASc.SASDGetValue(lngSout, "REPAIR_DESC" & "[" & i & "]")
         pData(CONST_REPAIR_EQ_SYSTEM_CODE) = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_CODE" & "[" & i & "]")
         pData(CONST_REPAIR_SERVICE_CODE) = gSASc.SASDGetValue(lngSout, "SERVICE_CODE" & "[" & i & "]")
         pData(CONST_REPAIR_ORDER_D_ID) = gSASc.SASDGetValue(lngSout, "REPAIR_ORDER_D_ID" & "[" & i & "]")
         pData(CONST_REPAIR_EQ_SYSTEM_ID) = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_ID" & "[" & i & "]")
         pData(CONST_REPAIR_EQ_SYSTEM_NAME) = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_NAME" & "[" & i & "]")
         mCArray1.Add pData
      Next i

      mCGridEx1.Rebind

      '***************GrdData2****************
      sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT_Q")
      RowCount = Val(sData)

      ReDim pData(CONST_P104_COL_COUNT - 1) As String

      For i = 0 To RowCount - 1
         pData(CONST_P104_PART_DOC_NO) = gSASc.SASDGetValue(lngSout, "PART_DOC_NO" & "[" & i & "]")
         pData(CONST_P104_PART_DOC_STATUS) = gSASc.SASDGetValue(lngSout, "PART_DOC_STATUS" & "[" & i & "]")
         pData(CONST_P104_PART_DOC_STATUS_DESC) = gSASc.SASDGetValue(lngSout, "PART_DOC_STATUS_DESC" & "[" & i & "]")
         pData(CONST_P104_PART_REQ_ID) = gSASc.SASDGetValue(lngSout, "PART_REQ_ID" & "[" & i & "]")
         pData(CONST_PART_REQ_DESC) = gSASc.SASDGetValue(lngSout, "PART_REQ_DESC" & "[" & i & "]")
         
         If pData(CONST_PART_REQ_DESC) <> "" Then
            If pData(CONST_P104_PART_DOC_STATUS_DESC) <> "" Then
               pData(CONST_P104_PART_DOC_STATUS_DESC) = pData(CONST_P104_PART_DOC_STATUS_DESC) & "(" & pData(CONST_PART_REQ_DESC) & ")"
            End If
         End If
         
         mCArray2.Add pData
      Next i

      mCGridEx2.Rebind

      '***************GrdData3****************
      sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT_R")
      RowCount = Val(sData)

      ReDim pData(CONST_SERVICE_PRIVATE_COL_COUNT - 1) As String

      For i = 0 To RowCount - 1
         pData(CONST_SERVICE_PRIVATE_DOC_NO) = gSASc.SASDGetValue(lngSout, "SERVICE_PRIVATE_DOC_NO" & "[" & i & "]")
         temp = gSASc.SASDGetValue(lngSout, "SERVICE_PRIVATE_DOC_STATUS" & "[" & i & "]")
         Select Case temp
         Case gReqStatus.Close
            pData(CONST_SERVICE_PRIVATE_DOC_STATUS) = CONST_WORK_STATUS_CLOSE
         Case Else
            pData(CONST_SERVICE_PRIVATE_DOC_STATUS) = ""
         End Select
         pData(CONST_SERVICE_PRIVATE_ID) = gSASc.SASDGetValue(lngSout, "SERVICE_PRIVATE_ID" & "[" & i & "]")
         mCArray3.Add pData
      Next i

      mCGridEx3.Rebind

      '***************GrdP104****************
      sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT_P")
      RowCount = Val(sData)

      ReDim pData(CONST_SALARY_COL_COUNT - 1) As String

      For i = 0 To RowCount - 1
         pData(CONST_SALARY_NUMBER) = i + 1
         pData(CONST_SALARY_NAME) = gSASc.SASDGetValue(lngSout, "FIRSTNAME" & "[" & i & "]") & "  " & gSASc.SASDGetValue(lngSout, "LASTNAME" & "[" & i & "]")
         pData(CONST_SALARY_CARD_ID) = FormatMask(gSASc.SASDGetValue(lngSout, "CARD_ID" & "[" & i & "]"), gConstCardIDMask)
         pData(CONST_SALARY_MAN_HOUR) = Format$(gSASc.SASDGetValue(lngSout, "MAN_HOUR" & "[" & i & "]"), "0.0")
         pData(CONST_SALARY_UNIT_COST) = gSASc.SASDGetValue(lngSout, "UNIT_COST" & "[" & i & "]")
         pData(CONST_SALARY_ENGINEER_ID) = gSASc.SASDGetValue(lngSout, "ENGINEER_ID" & "[" & i & "]")
         pData(CONST_SALARY_FIRSTNAME) = gSASc.SASDGetValue(lngSout, "FIRSTNAME" & "[" & i & "]")
         pData(CONST_SALARY_LASTNAME) = gSASc.SASDGetValue(lngSout, "LASTNAME" & "[" & i & "]")
         mCArray4.Add pData
      Next i

      mCGridEx4.Rebind

   GetMainData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMainData")
   err.Raise gErrhandler.LastErrNo, "GetMainData", gErrhandler.LastErrMsg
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดของงานที่ทำ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบริการ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)

   m_TotalWidth = 8

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_REPAIR_COL_COUNT)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)

   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-04", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 4

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_P104_COL_COUNT)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = False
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ EA2", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปิดงาน", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 4

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth)
   Call mCArray3.init(CONST_SERVICE_PRIVATE_COL_COUNT)
   Call mCGridEx3.InitObject(grdData3, mCArray3, , False)

   mCGridEx3.AutoSortColumn = False
   mCGridEx3.NotColumnResize = False
   grdData3.AllowEdit = False
   grdData3.ColumnAutoResize = True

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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ - นามสกุล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประจำตัว", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชั่วโมง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 8

   Call CrateGrid(grdData4, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData4, m_GXColumns, m_TotalWidth)
   Call mCArray4.init(CONST_SALARY_COL_COUNT)
   Call mCGridEx4.InitObject(grdData4, mCArray4, , False)

   mCGridEx4.AutoSortColumn = False
   mCGridEx4.NotColumnResize = False
   grdData4.AllowEdit = False
   grdData4.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData4")
   err.Raise gErrhandler.LastErrNo, "InitGrdData4", gErrhandler.LastErrMsg
End Sub

Private Sub txtEstimate_effort_price_GotFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtEstimate_effort_price, 2, False)
   Call SetHighLightTextBox(txtEstimate_effort_price)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimate_effort_price_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEstimate_effort_price_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtEstimate_effort_price.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimate_effort_price_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEstimate_effort_price_LostFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtEstimate_effort_price, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimate_effort_price_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEstimate_part_price_GotFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtEstimate_part_price, 2, False)
   Call SetHighLightTextBox(txtEstimate_part_price)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimate_part_price_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEstimate_part_price_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtEstimate_part_price.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimate_part_price_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEstimate_part_price_LostFocus()
On Error GoTo ErrHandle
   
   Call SetReplaceFormatNumberTextBox(txtEstimate_part_price, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimate_part_price_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtHour_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtHour)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtHour_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBoss_name_Change()
   txtBoss_position.Text = cboBoss_name.Text2
End Sub

Private Sub cboBoss_name_Click()
   txtBoss_position.Text = cboBoss_name.Text2
End Sub

Private Sub cboClose_name_Y_Change()
   txtClose_position_Y.Text = cboClose_name_Y.Text2
End Sub

Private Sub cboClose_name_Y_Click()
   txtClose_position_Y.Text = cboClose_name_Y.Text2
End Sub

Private Sub cboClose_name_N_Change()
   txtClose_position_N.Text = cboClose_name_N.Text2
End Sub

Private Sub cboClose_name_N_Click()
   txtClose_position_N.Text = cboClose_name_N.Text2
End Sub

Private Sub txtName_Change()
   Dim temp As String
   temp = txtName.Text2
   If Len(temp) = 13 And temp <> "" Then
      temp = FormatCardId(temp)
      mskPersonalID.Text = temp
      mEngineer_id = txtName.value
   Else
      mskPersonalID.Text = gConstCardIDFormat
   End If
End Sub

Private Sub txtName_Click()
   Dim temp As String
   temp = txtName.Text2
   If Len(temp) = 13 And temp <> "" Then
      temp = FormatCardId(temp)
      mskPersonalID.Text = temp
      mEngineer_id = txtName.value
   Else
      mskPersonalID.Text = gConstCardIDFormat
   End If
End Sub

Private Sub txtObstacle_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtObstacle)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtObstacle_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim temp As String
   
   If MainMode = Ready Or MainMode = Initial Then
      mREPAIR_ORDER_ID = ""
   End If
   
   If MainMode = Ready Then
      MainMode = Initial
      Call SetMainMode(MainMode)
      Call SetMode(Me, MainMode)
      Call SetRepairMode
   End If
   mLock.UnlockUI

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP405)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_GotFocus")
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

   If MainMode <> Add And MainMode <> Edit Then
      If KeyCode = vbKeyReturn Then
            If Not CheckKeyDown_Permission(cmdP405.tag, KeyCode) Then
               GoTo BEFORE_EXIT
            End If
         
            cboService_code.Clear
            mDOC_NO = Trim$(txtP405.Text)
            If Not GetMainData(CONST_SERVICE_OPTION_ENTER) Then GoTo BEFORE_EXIT
               MainMode = Ready
               Call SetMode(Me, MainMode)
               Call SetMainMode(MainMode)
               Call SetRepairMode
               Call AddService_code
               Call FillDataGrdData1
               Call FillDataGrdData4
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

Private Sub txtP601_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Len(mRepair_req_id_new) > 0 Then
      cboService_code.Clear
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         MskMachineID.Text = gConstMachineFormat9
      Else ' นอกเงินทุน
         MskMachineID.Text = gConstMachineFormat8
      End If
      txtEq_make_name.Text = ""
      txtEq_model_name.Text = ""
   End If
   mLock.UnlockUI

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP601_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP601_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP601)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP601_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP601_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   Dim temp As String
   Dim curRow As Long
   
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      cboService_code.Clear
      If Len(Trim$(txtP601.Text)) > 0 Then
         temp = Trim$(txtP601.Text)
         If Not GetDataP601(temp) Then
            GoTo BEFORE_EXIT:
         End If
         Call AddService_code
         If mCArray1.ItemCount > 0 Then
'            curRow = grdData1.row
'            mCGridEx1.Rebind
'            grdData1.row = curRow
            Call FillDataGrdData1
         End If
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP601_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetDataP601(DOC_NO As String) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim varCount As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pRepairDocStatus As String
   Dim pFlagApprove As String
   Dim pRepairReqID As String
   Dim pSpID As String
   Dim pDocNo As String
   Dim pDohno As String
   Dim pEqmakename As String
   Dim pEqmodelname As String
   Dim pApproveDate As String
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strLike As String
   
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   GetDataP601 = False
   
   strServiceName = "E4_SrhRepairReq"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", DOC_NO) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO_LIKE", "N") Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = Val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = Val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   varCount = 9  'จำนวนตัวแปรที่จะเรียกจาก service
   ReDim aStart(varCount) As Long
   ReDim aString(varCount) As String
   ReDim aEof(varCount) As Boolean
   
   For i = 0 To varCount - 1
      aStart(i) = 1
   Next i
   
   aString(0) = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_DOC_STATUS")
   aString(1) = SASDGetValue(gSASc, lngSout, "FLAG_APPROVE")
   aString(2) = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_ID")
   aString(3) = SASDGetValue(gSASc, lngSout, "SP_ID")
   aString(4) = SASDGetValue(gSASc, lngSout, "DOC_NO")
   aString(5) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(6) = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
   aString(7) = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
   aString(8) = SASDGetValue(gSASc, lngSout, "APPROVE_DATE")
   
   pRepairDocStatus = GetParam(aString(0), aStart(0), aEof(0))
   pFlagApprove = GetParam(aString(1), aStart(1), aEof(1))
   pRepairReqID = GetParam(aString(2), aStart(2), aEof(2))
   pSpID = GetParam(aString(3), aStart(3), aEof(3))
   pDocNo = GetParam(aString(4), aStart(4), aEof(4))
   pDohno = GetParam(aString(5), aStart(5), aEof(5))
   pEqmakename = GetParam(aString(6), aStart(6), aEof(6))
   pEqmodelname = GetParam(aString(7), aStart(7), aEof(7))
   pApproveDate = GetParam(aString(8), aStart(8), aEof(8))
   
   If pRepairDocStatus = gReqStatus.Approve _
      And pFlagApprove = "Y" Then
      If Len(mRepair_req_id_old) = 0 Then
         mRepair_req_id_old = mRepair_req_id_new
      End If
      mRepair_req_id_new = pRepairReqID
      mSP_ID = pSpID
      txtP601.Text = pDocNo
      MskMachineID.Text = Format_Machine(pDohno)
      txtEq_make_name.Text = pEqmakename
      txtEq_model_name.Text = pEqmodelname
      mApproveDate = ThaiDate(pApproveDate)
   ElseIf pRepairDocStatus = gReqStatus.Close Then
      MsgBox GetMsg(Load_Data_Fail, "ใบรายงานขอซ่อมปิดงานแล้ว"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT:
   ElseIf pRepairDocStatus = gReqStatus.Open Then
      MsgBox GetMsg(Load_Data_Fail, "ใบรายงานขอซ่อมยังไม่อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT:
'   Else
'      MsgBox GetMsg(Load_Data_Fail, "เลือกใบรายงานขอซ่อมได้เฉพาะที่อนุมัติ แล้ว และยังไม่ปิดงานเท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
'      GoTo BEFORE_EXIT:
   End If
   
   GetDataP601 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataP601")
   err.Raise gErrhandler.LastErrNo, "GetDataP601", gErrhandler.LastErrMsg
End Function

Private Sub SetMainMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim UI As control

   Select Case Mode
   Case Enum_ScrMode.Initial
      fraTab.Enabled = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False: cmdEdit2.Enabled = False
      cmdAdd.Visible = True: cmdEdit.Visible = False
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      cmdSave2.Visible = False: cmdCancel2.Visible = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.name <> txtP405.name Then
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
            ElseIf UI.name = mskPersonalID.name Then
               UI.Enabled = False
               UI.TabStop = False
               mskPersonalID.Text = gConstCardIDFormat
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
            UI.listindex = -1
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = False
            UI.TabStop = False
            UI.listindex = -1
            UI.Text = ""
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = False
            UI.TabStop = False
            UI.value = 0
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is CommandButton Then
            If UI.name = cmdAdd.name Or UI.name = cmdExit.name Or _
               UI.name = cmdSearch.name Or UI.name = cmdP405.name Then
               UI.Enabled = cBoolTag(UI.tag)
            Else
               UI.Enabled = False
            End If
         End If
      Next
      cboService_code.Clear
      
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

   Case Enum_ScrMode.Add
      fraTab.Enabled = False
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
            ElseIf UI.name = mskPersonalID.name Then
               UI.Enabled = True
               UI.TabStop = True
               mskPersonalID.Text = gConstCardIDFormat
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
            UI.TabStop = True
            UI.listindex = -1
            UI.Text = ""
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
            UI.value = 0
         ElseIf TypeOf UI Is CommandButton Then
            If UI.name = cmdAdd.name Then
               UI.Enabled = False
            ElseIf UI.name = "cmdP405" Then
               UI.Enabled = False
            Else
               UI.Enabled = cBoolTag(UI.tag)
            End If
         End If
      Next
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
      fraTab.Enabled = False
      cmdAdd.Enabled = False: cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      cmdAdd.Visible = False: cmdEdit.Visible = True
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = False
            UI.TabStop = True
'            If UI.Name = txtP405.Name Then
'               UI.Locked = True
'               UI.TabStop = False
'            Else
'               UI.Locked = False
'               UI.TabStop = True
'            End If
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
            UI.TabStop = True
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is CommandButton Then
            If UI.name = cmdEdit.name Then
               UI.Enabled = False
            ElseIf UI.name = "cmdP405" Then
               UI.Enabled = False
            Else
               UI.Enabled = cBoolTag(UI.tag)
            End If
         End If
      Next
   Case Enum_ScrMode.Ready
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.name <> txtP405.name Then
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
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is CommandButton Then
            UI.Enabled = False
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Enabled = False
            UI.TabStop = False
         End If
      Next
      fraTab.Enabled = True
      cmdP405.Enabled = cBoolTag(cmdP405.tag)
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Enabled = IIf(mRepairReqDocStatus = "C" Or chkClose.value = 1, False, cBoolTag(cmdEdit.tag))
      cmdDelete.Enabled = IIf(mRepairReqDocStatus = "C" Or chkClose.value = 1, False, cBoolTag(cmdDelete.tag))
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdExit.Enabled = True
      cmdAdd.Visible = True: cmdEdit.Visible = True
      cmdDelete.Visible = True: cmdSearch.Visible = True
      cmdPrint.Visible = True: cmdSave.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      cmdEdit2.Enabled = cBoolTag(cmdEdit2.tag): cmdSave2.Visible = False
      cmdCancel2.Visible = False
   End Select
   
   txtEq_make_name.Enabled = False
   txtEq_model_name.Enabled = False
   MskMachineID.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMainMode")
   err.Raise gErrhandler.LastErrNo, "SetMainMode", gErrhandler.LastErrMsg
End Sub

Private Function SetRepairMode() As Boolean
On Error GoTo ErrHandle
Dim bdata As Boolean

   If MainMode = Initial Or MainMode = Ready Then
      bdata = False
      cmdAdd_eq.Enabled = False
      cmdEdit_eq.Enabled = False
      cmdDel_eq.Enabled = False
      Call SetTextRepair(bdata)
   Else
      cmdAdd_eq.Enabled = True

      If grdData1.ItemCount > 0 Then
         grdData1.Enabled = True
         grdData1.TabStop = True
         bdata = True
         cmdEdit_eq.Enabled = True
         cmdDel_eq.Enabled = True
         Call SetTextRepair(bdata)
         cmdSysCode.Enabled = True
      Else
         grdData1.Enabled = False
         grdData1.TabStop = False
         bdata = False
         cmdEdit_eq.Enabled = False
         cmdDel_eq.Enabled = False
         Call SetTextRepair(bdata)
         cmdSysCode.Enabled = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetRepairMode")
   err.Raise gErrhandler.LastErrNo, "SetRepairMode", gErrhandler.LastErrMsg
End Function

Private Sub SetTextRepair(bdata As Boolean)
On Error GoTo ErrHandle

   If bdata = False Then
      txtRepair_desc.Locked = True
      txtSysCode.Locked = True
      cboService_code.Locked = True
   Else
      txtRepair_desc.Locked = False
      txtSysCode.Locked = False
      cboService_code.Locked = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextRepair")
   err.Raise gErrhandler.LastErrNo, "SetTextRepair", gErrhandler.LastErrMsg
End Sub

Private Sub AddService_code()
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To 9
      cboService_code.AddItem (mSP_ID & i)
      cboService_code.ItemData(cboService_code.NewIndex) = mSP_ID & i
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddService_code")
   err.Raise gErrhandler.LastErrNo, "AddService_code", gErrhandler.LastErrMsg
End Sub

Private Function ReplaceChk(pString As String) As String
On Error GoTo ErrHandle

   If pString = gReqStatus.Close Then
      ReplaceChk = "1"
   Else
      ReplaceChk = "0"
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceChk")
   err.Raise gErrhandler.LastErrNo, "ReplaceChk", gErrhandler.LastErrMsg
End Function

Private Sub SetComboMin()
On Error GoTo ErrHandle

   cboMin.Clear
   cboMin.AddItem FULL_HOUR
   cboMin.AddItem HALF_HOUR

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetComboMin")
   err.Raise gErrhandler.LastErrNo, "SetComboMin", gErrhandler.LastErrMsg
End Sub

Private Sub SetEngineer(bCanEdit As Boolean)
On Error GoTo ErrHandle

   If bCanEdit = True Then
      cmdAdd_detail2.Enabled = False
      cmdEdit_detail2.Enabled = False
      cmdDel_detail2.Enabled = False
   Else
      cmdAdd_detail2.Enabled = True
      If grdData4.ItemCount > 0 Then
         mskPersonalID.Enabled = True
         cmdPersonalID.Enabled = True
         cmdEdit_detail2.Enabled = True
         cmdDel_detail2.Enabled = True
      Else
         mskPersonalID.Enabled = False
         cmdPersonalID.Enabled = False
         cmdEdit_detail2.Enabled = False
         cmdDel_detail2.Enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEngineer")
   err.Raise gErrhandler.LastErrNo, "SetEngineer", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextEngineer(bEnabled As Boolean)
On Error GoTo ErrHandle

   If bEnabled = False Then
      mskPersonalID.Enabled = False
      cmdPersonalID.Enabled = False
      txtName.Enabled = False
   Else
      mskPersonalID.Enabled = False
      cmdPersonalID.Enabled = True
      txtName.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextEngineer")
   err.Raise gErrhandler.LastErrNo, "SetTextEngineer", gErrhandler.LastErrMsg
End Sub

Private Function ListIndexID(Combo1 As ComboBox) As Long
On Error GoTo ErrHandle
   Dim pData As Long
   
   If Combo1.listindex = -1 Then
      pData = FindStringIndex(Combo1, Combo1.Text, True)
   Else
      pData = Combo1.listindex
   End If
   ListIndexID = pData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListIndexID")
   err.Raise gErrhandler.LastErrNo, "ListIndexID", gErrhandler.LastErrMsg
End Function

Private Sub txtRepair_desc_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRepair_desc)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRepair_desc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtStart_meter_GotFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtStart_meter, 0, False)
   Call SetHighLightTextBox(txtStart_meter)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtStart_meter_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtStart_meter_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtStart_meter.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtStart_meter_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtStart_meter_LostFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtStart_meter, 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtStart_meter_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSysCode_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If MainMode = Initial Then
      GoTo BEFORE_EXIT:
   End If
   
   mEq_system_id = ""
   txtSys_name.Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_System_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSysCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSysCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSysCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSysCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim code As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtSysCode.Text)) = 0 Then
      GoTo BEFORE_EXIT:
   End If

   code = Trim$(txtSysCode.Text)
   If Not GetEq_System(code) Then
      GoTo BEFORE_EXIT:
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtSysCode.Enabled Then
      txtSysCode.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtSysCode.Enabled Then
      txtSysCode.SetFocus
   End If
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_System_Code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetEq_System(mEq_System_Code As String) As Boolean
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

   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtSysCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

'   If gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_LEVEL") = CONST_EQ_SYSTEM_LEVEL_MAIN Then
'      MsgBox GetMsg(No_Data_Match, "รหัสระบบ", "ต้องเป็นรหัสระบบย่อย"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If txtSysCode.Enabled Then
'         txtSysCode.SetFocus
'      End If
'      GoTo BEFORE_EXIT:
'   Else
      mEq_system_id = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_ID")
      txtSys_name.Text = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_NAME")
'   End If
   
   GetEq_System = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEq_System")
   err.Raise gErrhandler.LastErrNo, "GetEq_System", gErrhandler.LastErrMsg
End Function

Private Sub ClearCloseJob()
On Error GoTo ErrHandle

   optObstacle_Y.value = True
   cboClose_name_Y.Text = ""
   txtClose_position_Y.Text = ""
   txtObstacle.Text = ""
   cboClose_name_N.Text = ""
   txtClose_position_N.Text = ""
   mskDate_close_N.Text = gConstMskDate
   mskDate_close_Y.Text = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCloseJob")
   err.Raise gErrhandler.LastErrNo, "ClearCloseJob", gErrhandler.LastErrMsg
End Sub

Private Sub SetColor(blueColor As Boolean)
On Error GoTo ErrHandle
   
   If blueColor = True Then
      lblDate21.ForeColor = BLUE_COLOR
      Frame1.ForeColor = BLUE_COLOR
      Label2.ForeColor = BLUE_COLOR
      lblDate22.ForeColor = BLUE_COLOR
   Else
      lblDate21.ForeColor = BLACK_COLOR
      Frame1.ForeColor = BLACK_COLOR
      Label2.ForeColor = BLACK_COLOR
      lblDate22.ForeColor = BLACK_COLOR
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetColor")
   err.Raise gErrhandler.LastErrNo, "SetColor", gErrhandler.LastErrMsg
End Sub
