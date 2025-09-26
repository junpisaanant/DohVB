VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS731 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   9165
   ClientLeft      =   765
   ClientTop       =   1155
   ClientWidth     =   13500
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9165
   ScaleWidth      =   13500
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame10 
      BackColor       =   &H00FFFFFF&
      Height          =   585
      Left            =   7500
      TabIndex        =   136
      Top             =   330
      Width           =   4185
      Begin VB.OptionButton optSame_org_Y 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เบิกภายในศูนย์เครื่องจักรกล"
         Height          =   405
         Left            =   390
         TabIndex        =   138
         Top             =   120
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.OptionButton optSame_org_N 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เบิกข้ามศูนย์เครื่องจักรกล"
         Height          =   435
         Left            =   2340
         TabIndex        =   137
         Top             =   120
         Width           =   1575
      End
   End
   Begin VB.Frame fra2 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   4965
      Left            =   270
      TabIndex        =   74
      Top             =   7110
      Visible         =   0   'False
      Width           =   1140
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Height          =   1335
         Left            =   120
         TabIndex        =   102
         Top             =   3540
         Width           =   11415
         Begin VB.CommandButton cmdAdd_desc 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10050
            TabIndex        =   48
            Top             =   180
            Width           =   1185
         End
         Begin VB.CommandButton cmdEdit_desc 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   10050
            TabIndex        =   49
            Top             =   540
            Width           =   1185
         End
         Begin VB.CommandButton cmdDel_desc 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10050
            TabIndex        =   50
            Top             =   900
            Width           =   1185
         End
         Begin EMS.SmartTextBox txtDesc_species 
            Height          =   315
            Left            =   2700
            TabIndex        =   43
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
            TabIndex        =   46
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
            TabIndex        =   44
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
            TabIndex        =   47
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
            TabIndex        =   45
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
            TabIndex        =   42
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
            ForeColor       =   &H00C00000&
            Height          =   375
            Left            =   0
            TabIndex        =   112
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
            TabIndex        =   107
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
            TabIndex        =   106
            Top             =   900
            Width           =   1095
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            Height          =   375
            Left            =   5220
            TabIndex        =   105
            Top             =   180
            Width           =   375
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชนิด"
            ForeColor       =   &H00C00000&
            Height          =   375
            Left            =   2220
            TabIndex        =   104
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
            TabIndex        =   103
            Top             =   180
            Width           =   255
         End
      End
      Begin GridEX20.GridEX grdData2 
         Height          =   3375
         Left            =   120
         TabIndex        =   41
         Top             =   120
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   5953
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
         Column(1)       =   "frmEMSS731.frx":0000
         Column(2)       =   "frmEMSS731.frx":0124
         Column(3)       =   "frmEMSS731.frx":021C
         Column(4)       =   "frmEMSS731.frx":0318
         Column(5)       =   "frmEMSS731.frx":0410
         Column(6)       =   "frmEMSS731.frx":0518
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS731.frx":0610
         FormatStyle(2)  =   "frmEMSS731.frx":06F0
         FormatStyle(3)  =   "frmEMSS731.frx":084C
         FormatStyle(4)  =   "frmEMSS731.frx":08FC
         FormatStyle(5)  =   "frmEMSS731.frx":09B0
         FormatStyle(6)  =   "frmEMSS731.frx":0A88
         ImageCount      =   0
         PrinterProperties=   "frmEMSS731.frx":0B40
      End
      Begin VB.Shape shpFra2 
         Height          =   4995
         Left            =   0
         Top             =   6000
         Width           =   11655
      End
   End
   Begin EMS_Control.SmartTab SmartTab1 
      Height          =   375
      Left            =   120
      TabIndex        =   17
      Top             =   780
      Width           =   8235
      _ExtentX        =   20346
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
      TabIndex        =   101
      Top             =   0
      Width           =   11685
      Begin VB.Frame fraCaseStock 
         BackColor       =   &H00FFFFFF&
         Height          =   705
         Left            =   2790
         TabIndex        =   133
         Top             =   -60
         Visible         =   0   'False
         Width           =   2205
         Begin VB.OptionButton OptStock_E7 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เข้าคลังพัสดุ"
            Height          =   255
            Left            =   60
            TabIndex        =   7
            Top             =   120
            Value           =   -1  'True
            Width           =   1125
         End
         Begin VB.OptionButton OptStock_Lubricate 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เข้าโรงงาน/หน่วยหล่อลื่น"
            Height          =   255
            Left            =   60
            TabIndex        =   8
            Top             =   390
            Width           =   2055
         End
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame7"
         Height          =   375
         Left            =   5040
         TabIndex        =   126
         Top             =   420
         Width           =   2445
         Begin VB.CommandButton cmdP608 
            Caption         =   "..."
            Height          =   300
            Left            =   2085
            TabIndex        =   16
            Top             =   0
            Width           =   300
         End
         Begin EMS.SmartTextBox txtP608 
            Height          =   315
            Left            =   945
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   0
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
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงพ.6-08"
            ForeColor       =   &H00C00000&
            Height          =   255
            Left            =   -75
            TabIndex        =   127
            Top             =   0
            Width           =   975
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame6"
         Height          =   375
         Left            =   2805
         TabIndex        =   123
         Top             =   420
         Visible         =   0   'False
         Width           =   4665
         Begin VB.CommandButton cmdP405 
            Caption         =   "..."
            Height          =   300
            Left            =   4275
            TabIndex        =   14
            Top             =   0
            Width           =   300
         End
         Begin EMS.SmartTextBox txtP601 
            Height          =   315
            Left            =   930
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   0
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
         Begin EMS.SmartTextBox txtP405 
            Height          =   315
            Left            =   3180
            TabIndex        =   13
            Top             =   0
            Width           =   1095
            _ExtentX        =   1931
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
            ForeColor       =   &H00C00000&
            Height          =   255
            Left            =   60
            TabIndex        =   125
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงพ.4-05"
            ForeColor       =   &H00C00000&
            Height          =   255
            Left            =   2160
            TabIndex        =   124
            Top             =   0
            Width           =   975
         End
      End
      Begin VB.Frame Frame13 
         BackColor       =   &H00FFFFFF&
         Height          =   435
         Left            =   0
         TabIndex        =   121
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
            Left            =   1260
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
         TabIndex        =   116
         Top             =   -60
         Width           =   8895
         Begin VB.CommandButton cmdDoc_date 
            Height          =   300
            Left            =   5850
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   60
            Width           =   300
         End
         Begin VB.CommandButton cmdDoc_no 
            Caption         =   "..."
            Height          =   300
            Left            =   8610
            TabIndex        =   9
            Top             =   60
            Width           =   300
         End
         Begin EMS.SmartTextBox txtDoc_no 
            Height          =   315
            Left            =   6990
            TabIndex        =   6
            Top             =   60
            Width           =   1575
            _ExtentX        =   2778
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
            Left            =   3960
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   60
            Width           =   375
            _ExtentX        =   661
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
            Left            =   4710
            TabIndex        =   4
            Top             =   60
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskMachineID 
            Height          =   315
            Left            =   1215
            TabIndex        =   2
            Top             =   105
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
            Left            =   3000
            TabIndex        =   131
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
            Left            =   2805
            TabIndex        =   132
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
            Left            =   3645
            TabIndex        =   120
            Top             =   60
            Width           =   270
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   15
            TabIndex        =   119
            Top             =   60
            Width           =   1560
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   0
            Left            =   4350
            TabIndex        =   118
            Top             =   60
            Width           =   315
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึก"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   6195
            TabIndex        =   117
            Top             =   60
            Width           =   795
         End
      End
      Begin VB.Frame Frame11 
         BackColor       =   &H00FFFFFF&
         Height          =   435
         Left            =   0
         TabIndex        =   122
         Top             =   300
         Width           =   2715
         Begin VB.OptionButton optFor_job_R 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ซ่อมบำรุง"
            Height          =   255
            Left            =   1500
            TabIndex        =   11
            Top             =   120
            Width           =   1035
         End
         Begin VB.OptionButton optFor_job_L 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บริการหล่อลื่น"
            Height          =   255
            Left            =   60
            TabIndex        =   10
            Top             =   120
            Value           =   -1  'True
            Width           =   1335
         End
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   390
      Left            =   120
      TabIndex        =   65
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   390
      Left            =   1260
      TabIndex        =   66
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   390
      Left            =   2400
      TabIndex        =   67
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   390
      Left            =   9300
      TabIndex        =   70
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   390
      Left            =   3540
      TabIndex        =   68
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   390
      Left            =   4680
      TabIndex        =   69
      Top             =   6600
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9360
      TabIndex        =   89
      TabStop         =   0   'False
      Top             =   6180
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
      Left            =   6480
      TabIndex        =   90
      TabStop         =   0   'False
      Top             =   6180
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
      Left            =   3360
      TabIndex        =   91
      TabStop         =   0   'False
      Top             =   6180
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
      TabIndex        =   92
      TabStop         =   0   'False
      Top             =   6180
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
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   390
      Left            =   10440
      TabIndex        =   71
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame fra4 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   4995
      Left            =   2925
      TabIndex        =   75
      Top             =   7110
      Visible         =   0   'False
      Width           =   1020
      Begin GridEX20.GridEX grdData4 
         Height          =   3435
         Left            =   120
         TabIndex        =   59
         Top             =   120
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   6059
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
         Column(1)       =   "frmEMSS731.frx":0D18
         Column(2)       =   "frmEMSS731.frx":0E3C
         Column(3)       =   "frmEMSS731.frx":0F40
         Column(4)       =   "frmEMSS731.frx":1048
         Column(5)       =   "frmEMSS731.frx":1140
         Column(6)       =   "frmEMSS731.frx":1240
         Column(7)       =   "frmEMSS731.frx":1340
         Column(8)       =   "frmEMSS731.frx":144C
         Column(9)       =   "frmEMSS731.frx":1550
         Column(10)      =   "frmEMSS731.frx":1664
         Column(11)      =   "frmEMSS731.frx":1780
         Column(12)      =   "frmEMSS731.frx":187C
         Column(13)      =   "frmEMSS731.frx":1980
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS731.frx":1A7C
         FormatStyle(2)  =   "frmEMSS731.frx":1B5C
         FormatStyle(3)  =   "frmEMSS731.frx":1CB8
         FormatStyle(4)  =   "frmEMSS731.frx":1D68
         FormatStyle(5)  =   "frmEMSS731.frx":1E1C
         FormatStyle(6)  =   "frmEMSS731.frx":1EF4
         ImageCount      =   0
         PrinterProperties=   "frmEMSS731.frx":1FAC
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00EECCAA&
         Height          =   1035
         Left            =   1200
         TabIndex        =   87
         Top             =   3720
         Width           =   9195
         Begin VB.CommandButton cmdReturn_save 
            Caption         =   "บันทึกคืน"
            Height          =   300
            Left            =   7740
            TabIndex        =   64
            Top             =   600
            Width           =   1100
         End
         Begin EMS.SmartTextBox txtReturn_quantity 
            Height          =   315
            Left            =   4740
            TabIndex        =   63
            Top             =   600
            Width           =   975
            _ExtentX        =   1720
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
         Begin EMS.SmartTextBox txtReturn_part_code 
            Height          =   315
            Left            =   1500
            TabIndex        =   60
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
            TabIndex        =   62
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
            TabIndex        =   61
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
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            Height          =   255
            Left            =   2580
            TabIndex        =   100
            Top             =   600
            Width           =   735
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            Height          =   375
            Left            =   4320
            TabIndex        =   99
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขอะไหล่"
            ForeColor       =   &H00000000&
            Height          =   375
            Left            =   180
            TabIndex        =   98
            Top             =   240
            Width           =   1215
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
            TabIndex        =   97
            Top             =   600
            Width           =   870
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนที่คืน"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   3720
            TabIndex        =   88
            Top             =   660
            Width           =   975
         End
      End
      Begin VB.Shape shpFra4 
         Height          =   4995
         Left            =   0
         Top             =   6000
         Width           =   11655
      End
   End
   Begin VB.Frame fra3 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   5010
      Left            =   1605
      TabIndex        =   73
      Top             =   7110
      Width           =   1005
      Begin VB.Frame Frame9 
         BackColor       =   &H00D1F1F0&
         BorderStyle     =   0  'None
         Caption         =   "ยกเลิกการเบิก"
         Height          =   1215
         Left            =   120
         TabIndex        =   113
         Top             =   3660
         Width           =   11355
         Begin VB.CommandButton cmdCancel3 
            Caption         =   "ยกเลิก"
            Height          =   360
            Left            =   9900
            TabIndex        =   58
            Top             =   750
            Visible         =   0   'False
            Width           =   1275
         End
         Begin VB.CheckBox chkPartial_complete 
            BackColor       =   &H00D1F1F0&
            Caption         =   "ได้รับอะไหล่ครบแล้ว"
            Enabled         =   0   'False
            Height          =   315
            Left            =   180
            TabIndex        =   52
            Top             =   0
            Width           =   3675
         End
         Begin VB.CheckBox chkPartial_cancel2 
            BackColor       =   &H00D1F1F0&
            Caption         =   "ยกเลิกใบเบิก เนื่องจากมีการจ่ายผิดใบ"
            Height          =   315
            Left            =   180
            TabIndex        =   55
            Top             =   900
            Width           =   3675
         End
         Begin VB.CheckBox chkPartial_cancel1 
            BackColor       =   &H00D1F1F0&
            Caption         =   "ยกเลิกใบเบิก เนื่องจากไม่ต้องการจัดซื้อ"
            Height          =   315
            Left            =   180
            TabIndex        =   54
            Top             =   600
            Width           =   3675
         End
         Begin VB.CheckBox chkPartial_close 
            BackColor       =   &H00D1F1F0&
            Caption         =   "ปิดใบเบิก เนื่องจากไม่ต้องการอะไหล่ที่ค้างจ่าย"
            Height          =   315
            Left            =   180
            TabIndex        =   53
            Top             =   300
            Width           =   3675
         End
         Begin VB.CommandButton cmdSave3 
            Caption         =   "แก้ไข"
            Height          =   360
            Left            =   9900
            TabIndex        =   57
            Top             =   300
            Width           =   1275
         End
         Begin EMS.SmartTextBox txtReturn_remark 
            Height          =   840
            Left            =   4980
            TabIndex        =   56
            Top             =   300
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
            TabIndex        =   115
            Top             =   60
            Width           =   1515
         End
      End
      Begin GridEX20.GridEX grdData3 
         Height          =   3435
         Left            =   120
         TabIndex        =   51
         Top             =   120
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   6059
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
         Column(1)       =   "frmEMSS731.frx":2184
         Column(2)       =   "frmEMSS731.frx":22A8
         Column(3)       =   "frmEMSS731.frx":23AC
         Column(4)       =   "frmEMSS731.frx":24B4
         Column(5)       =   "frmEMSS731.frx":25AC
         Column(6)       =   "frmEMSS731.frx":26AC
         Column(7)       =   "frmEMSS731.frx":27AC
         Column(8)       =   "frmEMSS731.frx":28B8
         Column(9)       =   "frmEMSS731.frx":29CC
         Column(10)      =   "frmEMSS731.frx":2AE8
         Column(11)      =   "frmEMSS731.frx":2BEC
         Column(12)      =   "frmEMSS731.frx":2CE8
         Column(13)      =   "frmEMSS731.frx":2DB8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS731.frx":2E90
         FormatStyle(2)  =   "frmEMSS731.frx":2F70
         FormatStyle(3)  =   "frmEMSS731.frx":30CC
         FormatStyle(4)  =   "frmEMSS731.frx":317C
         FormatStyle(5)  =   "frmEMSS731.frx":3230
         FormatStyle(6)  =   "frmEMSS731.frx":3308
         ImageCount      =   0
         PrinterProperties=   "frmEMSS731.frx":33C0
      End
      Begin VB.Shape shpFra3 
         Height          =   4995
         Left            =   0
         Top             =   6000
         Width           =   11655
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   390
      Left            =   10440
      TabIndex        =   72
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame fra1 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   4935
      Left            =   90
      TabIndex        =   76
      Top             =   1200
      Width           =   12045
      Begin EMS.SmartTextBox txtRemark 
         Height          =   1035
         Left            =   180
         TabIndex        =   33
         Top             =   3840
         Width           =   4275
         _ExtentX        =   7541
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
      Begin VB.CheckBox chkApprove 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อนุมัติให้เบิก"
         Height          =   255
         Left            =   7500
         TabIndex        =   37
         Top             =   3600
         Width           =   1275
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้อนุมัติให้เบิก"
         ForeColor       =   &H00C00000&
         Height          =   1335
         Left            =   8940
         TabIndex        =   85
         Top             =   3600
         Width           =   2595
         Begin EMS.SmartTextBox txtApprovePosition 
            Height          =   315
            Left            =   780
            TabIndex        =   38
            Top             =   600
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
         Begin MSMask.MaskEdBox mskDate_approve 
            Height          =   300
            Left            =   840
            TabIndex        =   39
            Top             =   960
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
         Begin VB.CommandButton cmdDate_approve 
            Height          =   300
            Left            =   2160
            Style           =   1  'Graphical
            TabIndex        =   40
            Top             =   960
            Visible         =   0   'False
            Width           =   300
         End
         Begin EMS.ComboSelect cboApproveName 
            Height          =   315
            Left            =   120
            TabIndex        =   135
            Top             =   210
            Width           =   2370
            _ExtentX        =   4180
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
            ForeColor       =   &H00C00000&
            Height          =   255
            Index           =   2
            Left            =   420
            TabIndex        =   109
            Top             =   960
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00C00000&
            Height          =   315
            Left            =   120
            TabIndex        =   86
            Top             =   600
            Width           =   615
         End
      End
      Begin VB.Frame Frame8 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้เบิก"
         ForeColor       =   &H00C00000&
         Height          =   1335
         Left            =   4560
         TabIndex        =   83
         Top             =   3600
         Width           =   2565
         Begin VB.CommandButton cmdDate_Request 
            Height          =   300
            Left            =   2100
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   960
            Width           =   300
         End
         Begin EMS.SmartTextBox txtRequestPosition 
            Height          =   315
            Left            =   720
            TabIndex        =   34
            Top             =   600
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
         Begin MSMask.MaskEdBox mskDate_Request 
            Height          =   300
            Left            =   780
            TabIndex        =   35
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
            Left            =   90
            TabIndex        =   134
            Top             =   210
            Width           =   2370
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
            ForeColor       =   &H00C00000&
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   108
            Top             =   960
            Width           =   375
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00C00000&
            Height          =   315
            Left            =   60
            TabIndex        =   84
            Top             =   600
            Width           =   615
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายการอะไหล่ที่ใช้"
         Height          =   3495
         Left            =   120
         TabIndex        =   77
         Top             =   60
         Width           =   11415
         Begin VB.CommandButton cmdEq_system_id 
            Caption         =   "..."
            Height          =   300
            Left            =   4380
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   2340
            Width           =   300
         End
         Begin VB.CommandButton cmdMake 
            Caption         =   "..."
            Height          =   300
            Left            =   4380
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   2700
            Width           =   300
         End
         Begin VB.CommandButton cmdDel_part 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10185
            TabIndex        =   32
            Top             =   3120
            Width           =   1185
         End
         Begin VB.CommandButton cmdEdit_part 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   8955
            TabIndex        =   31
            Top             =   3120
            Width           =   1185
         End
         Begin VB.CommandButton cmdAdd_part 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   7725
            TabIndex        =   30
            Top             =   3120
            Width           =   1185
         End
         Begin VB.CommandButton cmdMachineBrandID 
            Caption         =   "..."
            Height          =   300
            Left            =   4380
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   3060
            Width           =   300
         End
         Begin EMS.SmartTextBox txtPart_type_name 
            Height          =   315
            Left            =   10500
            TabIndex        =   78
            TabStop         =   0   'False
            Top             =   2340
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
            TabIndex        =   79
            TabStop         =   0   'False
            Top             =   2340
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
            Left            =   2760
            TabIndex        =   27
            Top             =   3060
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
            TabIndex        =   23
            Top             =   2700
            Width           =   825
            _ExtentX        =   1455
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   6
            MaxValue        =   999999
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
         Begin EMS.SmartTextBox txtPart_name 
            Height          =   315
            Left            =   4740
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   3060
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
            Height          =   1995
            Left            =   120
            TabIndex        =   18
            Top             =   240
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   3519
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
            Column(1)       =   "frmEMSS731.frx":3598
            Column(2)       =   "frmEMSS731.frx":36BC
            Column(3)       =   "frmEMSS731.frx":37C0
            Column(4)       =   "frmEMSS731.frx":38C8
            Column(5)       =   "frmEMSS731.frx":39C8
            Column(6)       =   "frmEMSS731.frx":3ACC
            Column(7)       =   "frmEMSS731.frx":3BCC
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS731.frx":3CD8
            FormatStyle(2)  =   "frmEMSS731.frx":3DB8
            FormatStyle(3)  =   "frmEMSS731.frx":3F14
            FormatStyle(4)  =   "frmEMSS731.frx":3FC4
            FormatStyle(5)  =   "frmEMSS731.frx":4078
            FormatStyle(6)  =   "frmEMSS731.frx":4150
            ImageCount      =   0
            PrinterProperties=   "frmEMSS731.frx":4208
         End
         Begin EMS.SmartTextBox txtPart_order 
            Height          =   315
            Left            =   1200
            TabIndex        =   19
            Top             =   2340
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
            Left            =   2760
            TabIndex        =   24
            Top             =   2700
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   4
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
            Left            =   4740
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   2700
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
            Left            =   2760
            TabIndex        =   20
            Top             =   2340
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
            Left            =   4740
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   2340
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
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสระบบ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   2040
            TabIndex        =   129
            Top             =   2370
            Width           =   660
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   2115
            TabIndex        =   128
            Top             =   2700
            Width           =   585
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลำดับที่"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   675
            TabIndex        =   111
            Top             =   2340
            Width           =   480
         End
         Begin VB.Label Label44 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนที่ขอเบิก"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   90
            TabIndex        =   82
            Top             =   2700
            Width           =   1065
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1755
            TabIndex        =   81
            Top             =   3060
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
            TabIndex        =   80
            Top             =   2340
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
         TabIndex        =   110
         Top             =   3600
         Width           =   735
      End
      Begin VB.Shape shpFra1 
         Height          =   4995
         Left            =   0
         Top             =   6000
         Width           =   11655
      End
   End
   Begin VB.Label lblStatus 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C00000&
      Height          =   195
      Left            =   9180
      TabIndex        =   130
      Top             =   930
      Width           =   45
   End
   Begin VB.Label lbl16 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "สถานะ -"
      ForeColor       =   &H00C00000&
      Height          =   195
      Left            =   8520
      TabIndex        =   114
      Top             =   930
      Width           =   555
   End
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   255
      Left            =   120
      TabIndex        =   96
      Top             =   6180
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   375
      Left            =   2520
      TabIndex        =   95
      Top             =   6180
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   375
      Left            =   8280
      TabIndex        =   94
      Top             =   6180
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   375
      Left            =   5640
      TabIndex        =   93
      Top             =   6180
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS731"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS731"
Private Const SCREEN_ID = "EMSS731"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "บันทึกใบเบิกพัสดุ (เข้าคลังพัสดุ)"
Private Const CONST_F104_STATUS_CLOSE = "C"
Private Const CONST_EQ_SYSTEM_LEVEL_MAIN = "2"

Private Const CONST_SERVICE_OPTION_PARTIAL_CLOSE = "1"
Private Const CONST_SERVICE_OPTION_UNDO_PARTIAL_CLOSE = "2"
Private Const CONST_SERVICE_OPTION_CANCEL = "3"
Private Const CONST_SERVICE_OPTION_UNDO_CANCEL = "4"
Private Const CONST_SERVICE_OPTION_PARTIAL_CANCEL = "5"
Private Const CONST_SERVICE_OPTION_UNDO_PARTIAL_CANCEL = "6"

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

Private Const SERVICE_OPTION_ALL = "A"
Private Const SERVICE_OPTION_STOCK = "S"
Private Const SERVICE_OPTION_REPAIR = "R"
Private Const SERVICE_OPTION_LUBRICATE = "L"
Private Const SERVICE_OPTION_STOCK_STOREHOUSE = "H"

Private Const CONST_DOC_STATUS_O = "รออนุมัติ"
Private Const CONST_DOC_STATUS_A = "อนุมัติ"
Private Const CONST_DOC_STATUS_P = "จัดซื้อ"
Private Const CONST_DOC_STATUS_C = "รับอะไหล่แล้ว"
Private Const CONST_DOC_STATUS_X = "ยกเลิก"

Private Const CONST_FLAG_PARTIAL_REC_NAME = "(รับอะไหล่บางส่วน)"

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

Private Const CONST_M_COL_COUNT = 6
Private Const CONST_M_PART_ORDER = 0
Private Const CONST_M_DESC_SPECIES = 1
Private Const CONST_M_DESC_TYPE = 2
Private Const CONST_M_DESC_MODEL = 3
Private Const CONST_M_DESC_PART_NO = 4
Private Const CONST_M_DESC_OTHER = 5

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
Private Const CONST_P2_RETURN_QUANTITY = 9
Private Const CONST_P2_REAL_QUANTITY = 10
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

Private mMakeID As String
Private mPartID As String
Private mPart_Req_ID As String
Private mORG_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mDOC_NO As String
Private mDOC_DATE As String
Private mPERIOD As String
Private mBUDGET_YEAR As String
Private mFlag_For_Repair As String
Private mFLAG_FOR_JOB As String
Private mFlag_Same_Org As String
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
Private mRequest_Name As String
Private mRequest_Position As String
Private mRequest_Date As String
Private mAPPROVE_NAME As String
Private mAPPROVE_POSITION As String
Private mAPPROVE_DATE As String
Private mPay_User As String
Private mPAY_DATE As String
Private mCancel_Remark As String
Private mDOC_STATUS As String
Private mPartReqDesc As String
Private mFlagPartial As Boolean
Private mFlagSameOrg As Boolean
Private mDoc_Status_Desc As String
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
Private mSERVICE_OPTION As String
Private mP608_No As String
Private mP104_No As String
Private mGetModelDetail As Boolean
Private mModelID As String
Private mModelCode As String
Private mServiceCode As String
Private mView As Boolean
Private mCntPartPay As Integer

Private Sub chkApprove_Click()
On Error GoTo ErrHandle

   If chkApprove.value = 1 Then
      lblDate(2).Visible = True
      mskDate_approve.Visible = True
      cmdDate_approve.Visible = True
   Else
      lblDate(2).Visible = False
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

Private Sub Check3_Click()
On Error GoTo ErrHandle

'   If Check3.Value = 1 Then
'      Frame12.Visible = True
'   Else
'      Frame12.Visible = False
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkPartial_cancel2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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
   If Not mLock.LockUI Then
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
   Err.Raise gErrhandler.LastErrNo, "ClearDataDesc_Detail", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "SetTextDesc", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddDataDesc()
On Error GoTo ErrHandle

   cmdAdd_desc.Enabled = False
   cmdEdit_desc.Enabled = True
   cmdDel_desc.Enabled = True
   cmdEdit_desc.Caption = "บันทึกรายการ"  '"ตกลง"
   cmdDel_desc.Caption = "ยกเลิกรายการ"   '"ยกเลิก"
'Parinya 30/09/2004
'   cmdSave.Enabled = False
'   cmdCancel.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataDesc")
   Err.Raise gErrhandler.LastErrNo, "Case_AddDataDesc", gErrhandler.LastErrMsg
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
   txtPart_order.Text = grdData1.RowCount + 1
   If txtPart_order.Enabled Then txtPart_order.Enabled = False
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   StatusMode = Ready
   Call ClearAllData
   mDOC_NO = Trim$(txtDOC_NO.Text)
   If Not GetMainData() Then GoTo BEFORE_EXIT
      mLock.UnlockUI
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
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
   cmdCancel3.Visible = False
   mLock.UnlockUI
   If txtDOC_NO.Enabled Then txtDOC_NO.SetFocus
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim iRow As Long

   '************** Mode add **********
      If DescMode = Add Then
         cmdEdit_desc.Caption = "แก้ไขรายการ"
         cmdDel_desc.Caption = "ลบรายการ"
'Parinya 30/09/2004
'         cmdSave.Enabled = True
'         cmdCancel.Enabled = True
         Call ClearDataDesc_Detail
         Call SetDescMode
         Call FillDataGrdData2
'         cmdEq_Sysytem_Code.Enabled = False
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim i As Long
Dim iRow As Long

   '************** Mode add **********
      If OrderMode = Add Then
         cmdEdit_part.Caption = "แก้ไขรายการ"
         cmdDel_part.Caption = "ลบรายการ"
'Parinya 30/09/2004
'         cmdSave.Enabled = True
'         cmdCancel.Enabled = True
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
            mCArray1.Remove grdData1.RowIndex(grdData1.row)
            
            For i = 0 To mCArray1.ItemCount - 1
               mCArray1.data(i + 1, CONST_M_PART_ORDER) = i + 1
            Next i
            
            mCGridEx1.Rebind
'            cmdEq_Sysytem_Code.Enabled = False
            If grdData1.ItemCount > 0 Then
               grdData1.row = iRow
            End If
            Call SetOrderMode
            Call FillDataGrdData1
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบเบิก"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DeletePage1 Then GoTo BEFORE_EXIT
      MainMode = Initial
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      Call FillDataGrdData1
      Call FillDataGrdData2
      Call FillDataGrdData4
      Call SetOrderMode
      Call SetDescMode
      txtDOC_NO.Text = ""
   mLock.UnlockUI
   If txtDOC_NO.Enabled Then txtDOC_NO.SetFocus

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
      If mskDoc_date.Text <> gConstMskDate Then
         If Not Validate_Date(mskDoc_date.Text, True, , "วันที่ใบเบิก") Then
            Me.Enabled = True
            If mskDoc_date.Enabled And mskDoc_date.Visible Then
               mskDoc_date.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         txtPeriod.Text = GetPeriod(mskDoc_date.Text)
         txtYear.Text = GetBudgetYear(Trim$(mskDoc_date.Text))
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
   If Not mLock.LockUI Then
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
   
'   If blncmdAdd Then
'      For i = 0 To mCArray2.ItemCount
'         If val(mCArray2.data(i, CONST_M_PART_ORDER)) = val(Trim$(txtDesc_part_order.Text)) Then
'            MsgBox GetMsg(Duplicate_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
'            mLock.UnlockUI
'            If txtDesc_part_order.Enabled Then txtDesc_part_order.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'      Next i
'   End If

   Validate_DescDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DescDetail")
   Err.Raise gErrhandler.LastErrNo, "Validate_DescDetail", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_part_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '************** Mode add **********
   If OrderMode = Add Then
      If Not Validate_OrderDetail(True) Then GoTo BEFORE_EXIT
      Call Add_Data_To_GridOrder(True)
      Call ClearDataOrder_Detail
      Call SetEQ_System
      mLock.UnlockUI
      txtPart_order.Text = grdData1.RowCount + 1
      If txtPart_order.Enabled Then txtPart_order.Enabled = False
      If txtQuantity.Enabled Then txtQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '************** Mode Edit **********
   If Not Validate_OrderDetail(False) Then GoTo BEFORE_EXIT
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
      
      If val(txtDesc_part_order.Text) = 0 Then
         MsgBox GetMsg(Invalid_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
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
   Err.Raise gErrhandler.LastErrNo, "Validate_Desc_Eq", gErrhandler.LastErrMsg
End Function

Private Function Validate_OrderDetail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim i As Long
Dim target As Long

   Validate_OrderDetail = False
   target = grdData1.row
   
   If Not Validate_Order_Eq Then
      GoTo BEFORE_EXIT
   End If
   
   If blncmdAdd Then
      For i = 0 To mCArray1.ItemCount
         If mCArray1.data(i, CONST_N_PART_ID) = mPart_ID Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, "รายการอะไหล่ที่ใช้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtPART_CODE.Enabled Then txtPART_CODE.SetFocus
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      For i = 0 To mCArray1.ItemCount
         If i <> target Then
            If mCArray1.data(i, CONST_N_PART_ID) = mPart_ID Then
               MsgBox GetMsg(Duplicate_Data, "รายการอะไหล่ที่ใช้"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtPART_CODE.Enabled Then
                  txtPART_CODE.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
   End If

   Validate_OrderDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_OrderDetail")
   Err.Raise gErrhandler.LastErrNo, "Validate_OrderDetail", gErrhandler.LastErrMsg
End Function

Private Function Validate_Order_Eq() As Boolean
On Error GoTo ErrHandle
Dim isCancel As Boolean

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
      
      If val(txtPart_order.Text) = 0 Then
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

   If Len(Trim$(txtMAKE_CODE.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMAKE_CODE.Enabled Then
         txtMAKE_CODE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMake_name.Text)) = 0 Then
      If Not GetMake_Name Then
         MsgBox GetMsg(Invalid_Data, "ยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtMAKE_CODE.Enabled Then
            txtMAKE_CODE.SetFocus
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
   
   If Len(Trim$(txtPART_CODE.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPART_CODE.Enabled Then
         txtPART_CODE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPART_NAME.Text)) = 0 Then
      If Not GetPart_Name(True, isCancel, True) Then
         If (isCancel) Then GoTo BEFORE_EXIT
         MsgBox GetMsg(Invalid_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPART_CODE.Enabled Then
            txtPART_CODE.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   Validate_Order_Eq = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Order_Eq")
   Err.Raise gErrhandler.LastErrNo, "Validate_Order_Eq", gErrhandler.LastErrMsg
End Function

Private Sub cmdEq_system_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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
   Err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Sub

Private Sub cmdMachineBrandID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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
'''Dim Frm As frmEMSS831
'''Dim mCollect As clsPart
'''Set Frm = New frmEMSS831
'''Set mCollect = New clsPart
'''Set Frm.ColClsPart = mCollect
'''Frm.gMakeCode = Trim$(txtMake_code.Text)
'''Frm.Show vbModal
'''If Frm.gConfirm Then
'''   txtMake_code.Text = mCollect.MakeCode
'''   txtMake_name.Text = mCollect.MakeName
'''   txtPart_code.Text = mCollect.PartCode
'''   txtPart_name.Text = mCollect.PartName
'''   txtPart_type_code.Text = mCollect.PartTypeCode
'''   txtPart_type_name.Text = mCollect.PartTypeName
'''   mMakeID = mCollect.MakeID
'''   mPartID = mCollect.PartID
'''   mUnit_short_name = mCollect.UnitName
'''
'''   Unload Frm
'''   mLock.UnlockUI
'''   If txtPart_code.Enabled Then txtPart_code.SetFocus
'''   SendKeys "{ENTER}"
'''Else
'''   Unload Frm
'''End If

         '26/10/2004
         Dim data As Collection
         frmEMSS721.lMAKE_CODE = Trim$(txtMAKE_CODE.Text)
         frmEMSS721.CondPartStatus = "'Y'"
         Set data = New Collection
         frmEMSS721.show vbModal
         If frmEMSS721.Choose Then
            Set data = frmEMSS721.ColClsInventory
            txtMAKE_CODE.Text = data.Item(1).MakeCode
            txtMake_name.Text = data.Item(1).MakeName
            txtPART_CODE.Text = data.Item(1).PartCode
            txtPART_NAME.Text = data.Item(1).PartName
            txtPART_TYPE_CODE.Text = data.Item(1).PartTypeCode
            txtPART_TYPE_NAME.Text = data.Item(1).PartTypeName
            mMakeID = data.Item(1).MakeID
            mPartID = data.Item(1).PartID
            mPart_ID = mPartID
            mUnit_short_name = data.Item(1).UnitName
         End If
         Set data = Nothing
         Call Unload(frmEMSS721)
         Set frmEMSS721 = Nothing
         
         mLock.UnlockUI
         If txtPART_CODE.Enabled Then txtPART_CODE.SetFocus
         SendKeys "{ENTER}"
         
         '26/10/2004

BEFORE_EXIT:
   '''If Not mCollect Is Nothing Then Set mCollect = Nothing
   '''If Not Frm Is Nothing Then Set Frm = Nothing
   Exit Sub
ErrHandle:
   '''If Not mCollect Is Nothing Then Set mCollect = Nothing
   '''If Not Frm Is Nothing Then Set Frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpPartCode")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpPartCode", gErrhandler.LastErrMsg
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
   If Not mLock.LockUI Then
      Exit Function
   End If

   frmEMSS333s.lLOCK_DOH_NO = "Y"
'   frmEMSS731s.SetDocStatus = CONST_F104_STATUS_CLOSE
   frmEMSS333s.show vbModal
   
   If frmEMSS333s.gConfirm Then
      gFlagForJob = "S"
      Call ClearAllData
      txtDOC_NO.Text = frmEMSS333s.DOC_NO
      
      If Not GetMainData() Then GoTo BEFORE_EXIT
         mLock.UnlockUI
         SmartTab1.Selected(0) = True
         SmartTab1.DrawImage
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
   End If
   Unload frmEMSS333s
   
   '28/10/2004
   If mDOC_STATUS = CONST_DOC_STATUS_PURCHASE Or mDOC_STATUS = CONST_DOC_STATUS_CLOSE Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   End If
   '28/10/2004
   gFlagForJob = "S"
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

Private Function GetMainData() As Boolean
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
   Dim sTemp As String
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

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDOC_NO.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   bchkData = True
   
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
   
   strForJob = SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB")
   strForRepair = SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR")
   strStockType = SASDGetValue(gSASc, lngSout, "FLAG_STOCK_TYPE")
   If strForRepair <> "S" Or strStockType <> "1" Then
      MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " แสดงได้เฉพาะงานเพื่อ stock(เข้าคลัง) เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If bchkData = False Then
      MsgBox GetMsg(No_Data_Found, "เลขที่ พ.1-04"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If txtDOC_NO.Enabled Then
         txtDOC_NO.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   mPart_Req_ID = val(SASDGetValue(gSASc, lngSout, "PART_REQ_ID"))
   mORG_ID = val(SASDGetValue(gSASc, lngSout, "ORG_ID"))
   mORG_CODE_SCODE = SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE")
   mOrg_Name = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   mDOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   txtDOC_NO.Text = mDOC_NO
   mskDoc_date.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   txtPeriod.Text = SASDGetValue(gSASc, lngSout, "PERIOD")
   mBUDGET_YEAR = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   txtYear.Text = gSASc.SASDGetValue(lngSout, "BUDGET_YEAR")
   
   Select Case SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR")
   Case CONST_FLAG_FOR_REPAIR_R
      fraCaseStock.Visible = False
      Frame11.Visible = True
      Label1.Visible = True
      mskMachineID.Visible = True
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
      mskMachineID.Visible = False
      optFor_repair_R.value = False
      optFor_repair_S.value = True
      optFor_job_L.value = True
      optFor_job_R.value = False
      Frame6.Visible = False
      Frame7.Visible = False
      fraCaseStock.Visible = True
      
'  รอ เพิ่ม  07/07/2547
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
      optSame_org_Y.value = True
      optSame_org_N.value = False
   Case CONST_FLAG_SAME_ORG_NO
      optSame_org_Y.value = False
      optSame_org_N.value = True
   End Select
   
   mBudget_Equip_Type = SASDGetValue(gSASc, lngSout, "BUDGET_EQUIP_TYPE")
   txtP608.Text = SASDGetValue(gSASc, lngSout, "P608")
   mSERVICE_TABLE_ID = val(SASDGetValue(gSASc, lngSout, "SERVICE_TABLE_ID"))
   txtP405.Text = SASDGetValue(gSASc, lngSout, "P405")
   mREPAIR_ORDER_ID = val(SASDGetValue(gSASc, lngSout, "REPAIR_ORDER_ID"))
   txtP601.Text = SASDGetValue(gSASc, lngSout, "P601")
   Select Case SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR")
   Case CONST_FLAG_FOR_REPAIR_R
      mDOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         selFormatMask = gConstMachineMask9
      Else ' นอกเงินทุน
         selFormatMask = gConstMachineMask8
      End If
      mskMachineID.Text = FormatMask(gSASc.SASDGetValue(lngSout, "DOH_NO"), selFormatMask)
   Case CONST_FLAG_FOR_REPAIR_S
      mDOH_ID = ""
   
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         mskMachineID.Text = gConstMachineFormat9
      Else ' นอกเงินทุน
         mskMachineID.Text = gConstMachineFormat8
      End If
   End Select
   
   mEQ_MAKE_CODE = SASDGetValue(gSASc, lngSout, "EQ_MAKE_CODE")
   mEQ_MAKE_NAME = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
   mEQ_MODEL_CODE = SASDGetValue(gSASc, lngSout, "EQ_MODEL_CODE")
   mEQ_MODEL_NAME = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "DOC_REMARK")

   cboRequestName.Text = SASDGetValue(gSASc, lngSout, "REQUEST_NAME")
   txtRequestPosition.Text = SASDGetValue(gSASc, lngSout, "REQUEST_POSITION")
   mskDate_Request.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "REQUEST_DATE"))
   mPay_User = SASDGetValue(gSASc, lngSout, "PAY_USER")
   mPAY_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "PAY_DATE"))
   txtReturn_remark.Text = SASDGetValue(gSASc, lngSout, "CANCEL_REMARK")
   mDOC_STATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   If mDOC_STATUS = CONST_DOC_STATUS_OPEN Then
      chkApprove.value = 0
      cboApproveName.Text = ""
      txtApprovePosition.Text = ""
      mskDate_approve.Text = gConstMskDate
   Else
      chkApprove.value = 1
      mskDate_approve.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "APPROVE_DATE"))
   End If
   
   cboApproveName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_NAME")
   txtApprovePosition.Text = SASDGetValue(gSASc, lngSout, "APPROVE_POSITION")
   '**************** แสดงสถานะ *****************
   Select Case mDOC_STATUS
   Case CONST_DOC_STATUS_OPEN
      lblStatus.Caption = CONST_DOC_STATUS_O
   Case CONST_DOC_STATUS_APPROVE
      If SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC") = "N" Then
         lblStatus.Caption = CONST_DOC_STATUS_A
      Else
         lblStatus.Caption = CONST_DOC_STATUS_A & CONST_FLAG_PARTIAL_REC_NAME
      End If
   Case CONST_DOC_STATUS_PURCHASE
      If SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC") = "N" Then
         lblStatus.Caption = CONST_DOC_STATUS_P
      Else
         lblStatus.Caption = CONST_DOC_STATUS_P & CONST_FLAG_PARTIAL_REC_NAME
      End If
   Case CONST_DOC_STATUS_CLOSE
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      If SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC") = "N" Then
         lblStatus.Caption = CONST_DOC_STATUS_C
      Else
         lblStatus.Caption = CONST_DOC_STATUS_C & CONST_FLAG_PARTIAL_REC_NAME
      End If
   Case CONST_DOC_STATUS_CANCEL
      If SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC") = "N" Then
         lblStatus.Caption = CONST_DOC_STATUS_X
      Else
         lblStatus.Caption = CONST_DOC_STATUS_X & CONST_FLAG_PARTIAL_REC_NAME
      End If
   End Select
   
   mDOC_STATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   
   sTemp = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC")
   If sTemp = "N" Then
      mFlagPartial = False
   Else
      mFlagPartial = True
   End If
   mPartReqDesc = SASDGetValue(gSASc, lngSout, "PART_REQ_DESC")
   
   sTemp = SASDGetValue(gSASc, lngSout, "FLAG_SAME_ORG")
   If sTemp = "N" Then
      mFlagSameOrg = False
   Else
      mFlagSameOrg = True
   End If
   lblStatus.Caption = GetDocStatus("B", mDOC_STATUS, mPartReqDesc, mFlagPartial, mFlagSameOrg)
      
   mDoc_Status_Desc = SASDGetValue(gSASc, lngSout, "DOC_STATUS_DESC")
   mFlag_Partial_Rec = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC")
   mFlag_Partial_Close = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_CLOSE")
   txtCreater.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))

   '*********** TAB 1 *************
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_N"))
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
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_M"))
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
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_P"))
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
      lstock = val(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_STOCK_P", lngRow))
      pData(CONST_P1_QUANTITY_STOCK) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_STOCK_P", lngRow), 0, True)
      lnew = val(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_NEW_P", lngRow))
      pData(CONST_P1_QUANTITY_NEW) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_NEW_P", lngRow), 0, True)
      
      dUnit = val(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_P", lngRow))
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
   mCntPartPay = val(gSASc.SASDGetValue(lngSout, "COUNT_PART_PAY"))
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_P"))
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
      lstock = val(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_STOCK_P", lngRow))
      pData(CONST_P2_QUANTITY_STOCK) = lstock
      lnew = val(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_NEW_P", lngRow))
      pData(CONST_P2_QUANTITY_NEW) = lnew
      lreturn = val(SASDGetValue_Array(gSASc, lngSout, "RETURN_QUANTITY_P", lngRow))
      pData(CONST_P2_RETURN_QUANTITY) = lreturn
      pData(CONST_P2_REAL_QUANTITY) = (lstock + lnew) - lreturn
      dUnit = val(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_P", lngRow))
      pData(CONST_P2_UNIT_PRICE) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_P", lngRow), 2, True)
      pData(CONST_P2_TOTAL_PRICE) = Format_Number(CStr((lstock + lnew) * dUnit), 2, True)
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
   
   GetMainData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMainData")
   Err.Raise gErrhandler.LastErrNo, "GetMainData", gErrhandler.LastErrMsg
End Function

Private Sub cmdMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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
'''Dim Frm As frmEMSS851
'''Dim mCollect As clsMake
'''Set Frm = New frmEMSS851
'''Set mCollect = New clsMake
'''Set Frm.ColClsMake = mCollect
'''Frm.Show vbModal
'''If Frm.gConfirm Then
'''   txtMake_code.Text = mCollect.MakeCode
'''   txtMake_name.Text = mCollect.MakeName
'''   mMakeID = mCollect.MakeID
'''   Unload Frm
'''   mLock.UnlockUI
'''   If txtMake_code.Enabled Then txtMake_code.SetFocus
'''   SendKeys "{ENTER}"
'''Else
'''   Unload Frm
'''End If

         '26/10/2004
         frmEMSS722.SCREENNO = SCREEN_ID
         frmEMSS722.show vbModal
                  
         If frmEMSS722.Choose Then
            txtMAKE_CODE.Text = frmEMSS722.MakeCode
            txtMake_name.Text = frmEMSS722.MakeName
            mMakeID = frmEMSS722.MakeID
            Unload frmEMSS722
            mLock.UnlockUI
            If txtMAKE_CODE.Enabled Then txtMAKE_CODE.SetFocus
            SendKeys "{ENTER}"
         Else
            Unload frmEMSS722
         End If
         '26/10/2004


BEFORE_EXIT:
   '''If Not mCollect Is Nothing Then Set mCollect = Nothing
   '''If Not Frm Is Nothing Then Set Frm = Nothing
   If Not frmEMSS722 Is Nothing Then Set frmEMSS722 = Nothing
   Exit Sub
ErrHandle:
   '''If Not mCollect Is Nothing Then Set mCollect = Nothing
   '''If Not Frm Is Nothing Then Set Frm = Nothing
   If Not frmEMSS722 Is Nothing Then Set frmEMSS722 = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMakeCode")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMakeCode", gErrhandler.LastErrMsg
End Sub


Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF302
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(Trim$(txtDOC_NO.Text), "DOC_NO")
   Call clsReport.AddParam(Trim$(gUser.Org_ID), "ORG_ID")
   Call clsReport.AddParam(Trim$(gCurrBudgetEquipType), "BUDGET_EQUIP_TYPE")
   
    
   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Dim Errcode As Long

   If Not PrintReport(Errcode) Then GoTo BEFORE_EXIT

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

Private Sub cmdReturn_save_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_ReturnDetail Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridReturn
   If Not UpdateReturn Then
      GoTo BEFORE_EXIT:
   End If
   If GetMainData() Then
      MainMode = Ready
      StatusMode = Ready
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      Call SetOrderMode
      Call SetDescMode
      Call SetStatusMode
      Call FillDataGrdData1
      Call FillDataGrdData2
      Call FillDataGrdData4
      Call SetCheckStatus
      Call SetBCheck(False)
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdReturn_save_Click")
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
   
   i = val(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_QUANTITY_NEW)) + val(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_QUANTITY_STOCK))
   
   If i < val(txtReturn_quantity.Text) Then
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
   Err.Raise gErrhandler.LastErrNo, "Validate_ReturnDetail", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridReturn", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If StatusMode = Ready Then
      StatusMode = Edit
      cmdCancel3.Visible = True
      cmdCancel3.Enabled = True
      cmdSave3.Caption = "ตกลง"
      cmdCancel3.Caption = "ยกเลิก"
      Call SetCheckStatus
   Else
      cmdCancel3.Visible = False
      If Not CheckStatusPage3 Then
         StatusMode = Edit
         cmdCancel3.Visible = True
         cmdCancel3.Enabled = True
         cmdSave3.Caption = "ตกลง"
         cmdCancel3.Caption = "ยกเลิก"
         Call SetCheckStatus
         GoTo BEFORE_EXIT:
      End If
      If Not UpdateStatus Then
         GoTo BEFORE_EXIT:
      End If
      If Not GetMainData() Then GoTo BEFORE_EXIT
         cmdSave3.Caption = "แก้ไข"
         cmdCancel3.Visible = False
         MainMode = Ready
         StatusMode = Ready
         Call SetMode(Me, MainMode)
'         Call SetMainMode(MainMode)
         Call SetOrderMode
         Call SetStatusMode
         Call FillDataGrdData1
         Call FillDataGrdData2
         Call FillDataGrdData4
         Call SetCheckStatus
         Call SetBCheck(False)
         mLock.UnlockUI
         SmartTab1.Selected(2) = True
         SmartTab1.DrawImage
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
            mSERVICE_OPTION = CONST_SERVICE_OPTION_UNDO_PARTIAL_CLOSE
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
            mSERVICE_OPTION = CONST_SERVICE_OPTION_UNDO_PARTIAL_CANCEL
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
            mSERVICE_OPTION = CONST_SERVICE_OPTION_UNDO_CANCEL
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
            mSERVICE_OPTION = CONST_SERVICE_OPTION_PARTIAL_CLOSE
         End If
         
         If chkPartial_cancel2.value = 1 Then    '*** 5.Partial Cancel
            bFlag = True
            mSERVICE_OPTION = CONST_SERVICE_OPTION_PARTIAL_CANCEL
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
            mSERVICE_OPTION = CONST_SERVICE_OPTION_CANCEL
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
   
   CheckStatusPage3 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckStatusPage3")
   Err.Raise gErrhandler.LastErrNo, "CheckStatusPage3", gErrhandler.LastErrMsg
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

'''   Call SelectServiceTable
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdP608_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'''Private Sub SelectServiceTable()
'''On Error GoTo ErrHandle
'''
'''   Dim strID As String
'''   Dim strServiceOrderDetailID As String
'''   Dim strDocNo As String
'''   Dim strDohNo As String
'''   Dim strDohId As String
'''   Dim blnSelect As Boolean
'''
'''   frmEMSS332s.Show vbModal
'''
'''      blnSelect = frmEMSS332s.gSelect
'''      strDocNo = frmEMSS332s.DocNo
'''      strDohNo = frmEMSS332s.DohNo
'''      strServiceOrderDetailID = frmEMSS332s.ServiceTalbleDetailID
'''
'''   Unload frmEMSS332s
'''
'''   If Not blnSelect Then
'''      GoTo BEFORE_EXIT
'''   End If
'''
'''   txtP608.Text = strDocNo
'''   MskMachineID.Text = strDohNo
'''   If Len(Trim$(txtP608.Text)) > 0 Then
'''      If Not MySearchP608 Then
'''         GoTo BEFORE_EXIT:
'''      End If
'''   End If
'''
'''BEFORE_EXIT:
'''   Exit Sub
'''ErrHandle:
'''   Call gErrhandler.LogError(MODULE_NAME, "SelectServiceTable")
'''   MsgBox gErrhandler.LastErrMsg
'''   If Not gErrhandler.WriteErrorStackTrace() Then
'''      MsgBox gErrhandler.ErrorStack
'''   End If
'''End Sub

Private Sub cmdP405_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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
   Err.Raise gErrhandler.LastErrNo, "SelectP405", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Add
   Call SetMainMode(MainMode)
   Call SetMode(Me, Add)
   Call SetOrderMode
   Call SetDescMode
   Call SetEnableTab(False)
   Call SetBCheck(False)
   Call SetModeForJob
   cmdSave3.Caption = "แก้ไข"
   cmdSave3.Enabled = False
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '07/10/2004
   cmdEdit_part.Caption = "แก้ไขรายการ"
   cmdDel_part.Caption = "ลบรายการ"
   cmdEdit_desc.Caption = "แก้ไขรายการ"
   cmdDel_desc.Caption = "ลบรายการ"
   Call ClearDataOrder_Detail
   Call SetOrderMode
   Call FillDataGrdData1
   OrderMode = Initial
   '07/10/2004

   If MainMode = Edit Then
      txtDOC_NO.Text = mDOC_NO
      If GetMainData() Then
         MainMode = Ready
         StatusMode = Ready
      Else
         MainMode = Initial
      End If
   Else
      MainMode = Initial
      txtDOC_NO.Text = ""
   End If
   Call SetOrderMode
   Call SetDescMode
   Call SetStatusMode
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call FillDataGrdData1
   Call FillDataGrdData2
   Call FillDataGrdData4
   Call SetCheckStatus
   Call SetBCheck(False)
   cmdSave3.Enabled = False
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
   If Not mLock.LockUI Then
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Len(mP608_No) > 0 Then
'''      Call frmEMSS332.GetServiceTable
'''      Call frmEMSS332.RefreshMode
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
         
   '07/10/2004
   cmdEdit_part.Caption = "แก้ไขรายการ"
   cmdDel_part.Caption = "ลบรายการ"
   
   Call ClearDataOrder_Detail
   Call SetOrderMode
   Call FillDataGrdData1
   OrderMode = Initial
   '07/10/2004
   
   If SaveAllData Then
      txtDOC_NO.Text = mDOC_NO
      If Not GetMainData() Then
         GoTo BEFORE_EXIT:
      End If
      
      mLock.UnlockUI
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      MainMode = Ready
      StatusMode = Ready
      Call SetMainMode(MainMode)
      Call FillDataGrdData1
      Call FillDataGrdData2
      Call FillDataGrdData4
      Call SetOrderMode
      Call SetDescMode
      Call SetButtonEvent
      Call SetStatusMode
      Call SetCheckStatus
      Call SetBCheck(False)
'      Call SetMode(Me, MainMode)
'   Else
'      If Len(mDOC_NO) > 0 Then
'         txtDoc_no.Text = mDOC_NO
'         If Not GetMainData() Then
'            GoTo BEFORE_EXIT:
'         End If
'      End If
   End If
   
   cmdEdit_desc.Caption = "แก้ไขรายการ"
   cmdDel_desc.Caption = "ลบรายการ"
   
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
      If Not InsertPage1 Then
         GoTo BEFORE_EXIT:
      End If
   ElseIf MainMode = Edit Then
      If Not Updatepage1 Then
         GoTo BEFORE_EXIT:
      End If
   End If

   SaveAllData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveAllData")
   Err.Raise gErrhandler.LastErrNo, "SaveAllData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdDoc_no.tag = "SEARCH"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSave3.tag = "EDIT-STATUS"
   cmdReturn_save.tag = "EDIT-RETURN"
   
   Call InitForm_Style(Me)
   
   fra1.Height = 4995
   fra1.Left = 0
   fra1.Top = 1140
   fra1.Width = 11655
   
   fra2.Height = 4995
   fra2.Left = 0
   fra2.Top = 1140
   fra2.Width = 11655
   
   fra3.Height = 4995
   fra3.Left = 0
   fra3.Top = 1140
   fra3.Width = 11655
   
   fra4.Height = 4995
   fra4.Left = 0
   fra4.Top = 1140
   fra4.Width = 11655
   
   shpFra1.Top = 0
   shpFra2.Top = 0
   shpFra3.Top = 0
   shpFra4.Top = 0
   
   '********* InitGrid ********
   Call InitGrdData1
   Call InitGrdData2
   Call InitGrdData3
   Call InitGrdData4
   
   Call InitMaskMachine(mskMachineID)
   
   '********* Set Mode ********
   MainMode = Initial
   StatusMode = Initial
   OrderMode = Initial
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call SetOrderMode
   cmdSave3.Enabled = False
   
   '********* Set Mode2 ********
   If Len(mP608_No) > 0 Then
      If Len(mP104_No) > 0 Then
         txtDOC_NO.Text = mP104_No
         mskMachineID.Text = mDOH_NO
         MainMode = Ready
         StatusMode = Ready
         Call SetMainMode(MainMode)
         Call SetMode(Me, MainMode)
         Call SetOrderMode
         If Not GetMainData Then
            GoTo BEFORE_EXIT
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
         mskMachineID.Text = mDOH_NO
         If Not MySearchP608 Then
            GoTo BEFORE_EXIT:
         End If
         Call SetOrderMode
         Call SetDescMode
         Call SetEnableTab(False)
         Call SetBCheck(False)
'''         Call SetForFrm332
         cmdSave3.Caption = "แก้ไข"
         cmdSave3.Enabled = False
      End If
   End If
   
   SmartTab1.AddMenu ("รายการเบิกอะไหล่")
   SmartTab1.AddMenu ("รายการอะไหล่เทียบเท่า")
   'SmartTab1.AddMenu ("รายการจ่าย")
   'SmartTab1.AddMenu ("รายการคืน")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   cmdDoc_date.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_Request.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_approve.Picture = LoadResPicture("CALENDAR", 0)
   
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
   
   cboRequestName.Clone = gCboOfficer
   cboRequestName.LockLevel = cbsOffice
   
   cboApproveName.Clone = gCboOfficer
   cboApproveName.LockLevel = cbsOffice
     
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

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If

   ReDim pData(CONST_N_COL_COUNT - 1) As String

   lngP_Count = val(gSASc.SASDGetValue(lngSout, "P_COUNT"))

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
   Err.Raise gErrhandler.LastErrNo, "GetModelDetail", gErrhandler.LastErrMsg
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 2, jgexAlignLeft)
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
   Call mCArray1.Init(CONST_N_COL_COUNT)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)

   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = True
   grdData1.AllowEdit = False
   grdData1.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData1")
   Err.Raise gErrhandler.LastErrNo, "InitGrdData1", gErrhandler.LastErrMsg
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

   m_TotalWidth = 17

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.Init(CONST_M_COL_COUNT)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = True
   grdData2.AllowEdit = False
   grdData2.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData2")
   Err.Raise gErrhandler.LastErrNo, "InitGrdData2", gErrhandler.LastErrMsg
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
   Call mCArray3.Init(CONST_P1_COL_COUNT)
   Call mCGridEx3.InitObject(grdData3, mCArray3, , False)

   mCGridEx3.AutoSortColumn = False
   mCGridEx3.NotColumnResize = True
   grdData3.AllowEdit = False
'   grdData3.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData3")
   Err.Raise gErrhandler.LastErrNo, "InitGrdData3", gErrhandler.LastErrMsg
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คืน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้จริง", 2, jgexAlignRight)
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
   Call mCArray4.Init(CONST_P2_COL_COUNT)
   Call mCGridEx4.InitObject(grdData4, mCArray4, , False)

   mCGridEx4.AutoSortColumn = False
   mCGridEx4.NotColumnResize = True
   grdData4.AllowEdit = False
'   grdData3.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrdData4")
   Err.Raise gErrhandler.LastErrNo, "InitGrdData4", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call SmartTab1.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSS731 = Nothing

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
   Err.Raise gErrhandler.LastErrNo, "mskDate_approve_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Request_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_Request)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Request_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_Request_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskDoc_date_Change()
On Error GoTo ErrHandle

   txtPeriod.Text = ""
   txtYear.Text = ""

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
   Err.Raise gErrhandler.LastErrNo, "mskDoc_date_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskDoc_date_LostFocus()
On Error GoTo ErrHandle

   If mskDoc_date.Text = gConstMskDate Then
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskDoc_date.Text, True, , "วันที่ พ.1-04") Then
         Me.Enabled = True
         If mskDoc_date.Enabled And mskDoc_date.Visible Then
            mskDoc_date.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      txtPeriod.Text = GetPeriod(mskDoc_date.Text)
      txtYear.Text = GetBudgetYear(Trim$(mskDoc_date.Text))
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If AlertChangeJob(CONST_FLAG_FOR_REPAIR_R) Then
      fraCaseStock.Visible = False
      Label1.Visible = True
      mskMachineID.Visible = True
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
            mskMachineID.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            mskMachineID.Text = gConstMachineFormat8
         End If
         mREPAIR_ORDER_ID = ""
         Frame6.Visible = False
         Frame7.Visible = True
      ElseIf gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG Then
         optFor_job_R.value = True
         txtP608.Text = ""
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
            mskMachineID.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            mskMachineID.Text = gConstMachineFormat8
         End If
         mSERVICE_TABLE_ID = ""
         
         Frame6.Visible = True
         Frame7.Visible = False
      End If
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If AlertChangeJob(CONST_FLAG_FOR_REPAIR_S) Then
      txtP608.Text = ""
      txtP405.Text = ""
      txtP601.Text = ""
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         mskMachineID.Text = gConstMachineFormat9
      Else ' นอกเงินทุน
         mskMachineID.Text = gConstMachineFormat8
      End If
      mSERVICE_TABLE_ID = ""
      mREPAIR_ORDER_ID = ""
      
      Label1.Visible = False
      mskMachineID.Visible = False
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
   Err.Raise gErrhandler.LastErrNo, "AlertChangeJob", gErrhandler.LastErrMsg
End Function

Private Sub SetEQ_System()
On Error GoTo ErrHandle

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
   Call gErrhandler.LogError(MODULE_NAME, "SetEQ_System_TO_Stock")
   Err.Raise gErrhandler.LastErrNo, "SetEQ_System_TO_Stock", gErrhandler.LastErrMsg
End Sub

Private Sub optFor_job_R_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtP608.Text = ""
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskMachineID.Text = gConstMachineFormat8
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtP601.Text = ""
   txtP405.Text = ""
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskMachineID.Text = gConstMachineFormat8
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

Private Sub SmartTab1_Click(Index As Integer)
On Error GoTo ErrHandle

   If Index = 0 Then
      If MainMode = Ready Then
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
      End If
      fra1.Visible = True
      fra2.Visible = False
      fra3.Visible = False
      fra4.Visible = False
   ElseIf Index = 1 Then
      If MainMode = Ready Then
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
      End If
      fra1.Visible = False
      fra2.Visible = True
      fra3.Visible = False
      fra4.Visible = False
   ElseIf Index = 2 Then
      If MainMode = Ready Then
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
      End If
      fra1.Visible = False
      fra2.Visible = False
      fra3.Visible = True
      fra4.Visible = False
   ElseIf Index = 3 Then
      If MainMode = Ready Then
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
      End If
      fra1.Visible = False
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
            If UI.name <> txtDOC_NO.name Then
               UI.Locked = True
               UI.TabStop = False
               UI.Text = ""
            Else
               UI.Locked = False
               UI.TabStop = True
            End If
         ElseIf TypeOf UI Is MaskEdBox Then
            If UI.name = mskMachineID.name Then
               UI.Enabled = False
               UI.TabStop = False
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  mskMachineID.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  mskMachineID.Text = gConstMachineFormat8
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
            UI.Locked = True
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
            If UI.name = mskMachineID.name Then
               UI.Enabled = False
               UI.TabStop = False
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  mskMachineID.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  mskMachineID.Text = gConstMachineFormat8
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
            UI.Locked = False
            UI.TabStop = True
            UI.listindex = -1
            UI.Text = ""
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
            UI.value = 0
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
'      fraTab.Enabled = False
      cmdAdd.Enabled = False: cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      cmdAdd.Visible = False: cmdEdit.Visible = True
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
'            If UI.Name = txtDoc_no.Name Then
'               UI.Locked = True
'               UI.TabStop = False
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
            If UI.name = mskMachineID.name Then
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
            UI.Locked = False
            UI.TabStop = True
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = False
            UI.TabStop = False
         ElseIf TypeOf UI Is CommandButton Then
            If UI.name = cmdEdit.name Then
               UI.Enabled = False
            ElseIf UI.name = "cmdDoc_no" Then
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
            If UI.name <> txtDOC_NO.name Then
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
      
      '28/10/2004
      If mDOC_STATUS = CONST_DOC_STATUS_PURCHASE Or mDOC_STATUS = CONST_DOC_STATUS_CLOSE Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      End If
      '28/10/2004
      
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMainMode")
   Err.Raise gErrhandler.LastErrNo, "SetMainMode", gErrhandler.LastErrMsg
End Sub

Private Function SetOrderMode() As Boolean
On Error GoTo ErrHandle
Dim bdata As Boolean

   If MainMode = Initial Or MainMode = Ready Then
      bdata = False
      cmdAdd_part.Enabled = False
      cmdEdit_part.Enabled = False
      cmdDel_part.Enabled = False
      Call SetBrowser(False)
      Call SetTextOrder(bdata)
   Else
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
   Err.Raise gErrhandler.LastErrNo, "SetOrderMode", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "SetBrowser", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "SetDescMode", gErrhandler.LastErrMsg
End Function

Private Sub SetTextOrder(bdata As Boolean)
On Error GoTo ErrHandle

   If bdata = False Then
      cmdEq_system_id.Enabled = False
      cmdMake.Enabled = False
      cmdMachineBrandID.Enabled = False
      txtPart_order.Locked = True
      txtQuantity.Locked = True
      txtMAKE_CODE.Locked = True
      txtPART_CODE.Locked = True
      txtEq_system_no.Locked = True
   Else
      cmdMake.Enabled = True
      cmdMachineBrandID.Enabled = True
      txtPart_order.Locked = False
      txtQuantity.Locked = False
      txtMAKE_CODE.Locked = False
      txtPART_CODE.Locked = False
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
   Err.Raise gErrhandler.LastErrNo, "SetTextOrder", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDataOrder_Detail()
On Error GoTo ErrHandle

   txtPART_CODE.Text = ""
   mPart_ID = ""
   txtQuantity.Text = ""
   txtEq_system_no.Text = ""
   txtEq_system_name.Text = ""
   txtPART_NAME.Text = ""
   txtPart_order.Text = ""
   txtMAKE_CODE.Text = ""
   txtMake_name.Text = ""
   txtPART_TYPE_CODE.Text = ""
   txtPART_TYPE_NAME.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataOrder_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearDataOrder_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddDataOrder()
On Error GoTo ErrHandle

   cmdAdd_part.Enabled = False
   cmdEdit_part.Enabled = True
   cmdDel_part.Enabled = True
   cmdEdit_part.Caption = "บันทึกรายการ"  '"ตกลง"
   cmdDel_part.Caption = "ยกเลิกรายการ"   '"ยกเลิก"
'Parinya 30/09/2004
'   cmdSave.Enabled = False
'   cmdCancel.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataOrder")
   Err.Raise gErrhandler.LastErrNo, "Case_AddDataOrder", gErrhandler.LastErrMsg
End Sub

Private Sub grdData1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   'If Not mLock.LockUI Then
   '   Exit Sub
   'End If

   Call FillDataGrdData1

BEFORE_EXIT:
   'If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   'If Not mLock Is Nothing Then mLock.UnlockUI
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
      txtMAKE_CODE.Text = ""
      txtPART_CODE.Text = ""
      txtPART_NAME.Text = ""
      txtPART_TYPE_CODE.Text = ""
      txtQuantity.Text = ""
      mPart_ID = ""
      txtPART_TYPE_NAME.Text = ""
      txtMake_name.Text = ""
      txtEq_system_no.Text = ""
      txtEq_system_name.Text = ""
      mEq_system_id = ""
      GoTo BEFORE_EXIT
   End If

   txtPart_order.Text = Trim$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ORDER))
   txtMAKE_CODE.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_MAKE_CODE)
   txtPART_CODE.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_CODE)
   txtPART_NAME.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_NAME)
   txtPART_TYPE_CODE.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_TYPE_CODE)
   'txtQuantity.Text = Format_Number(mCArray1.data(grdData1.RowIndex(grdData1.Row), CONST_N_QUANTITY), 0, True)
   txtQuantity.Text = Format$(mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_QUANTITY), "0")
   mPart_ID = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_ID)
   txtPART_TYPE_NAME.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_PART_TYPE_NAME)
   txtMake_name.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_MAKE_NAME)
   txtEq_system_no.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_CODE)
   txtEq_system_name.Text = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_NAME)
   mEq_system_id = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_EQ_SYSTEM_ID)
   mUnit_short_name = mCArray1.data(grdData1.RowIndex(grdData1.row), CONST_N_UNIT_SHORT_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataGrdData1")
   Err.Raise gErrhandler.LastErrNo, "FillDataGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub grdData2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   'If Not mLock.LockUI Then
   '   Exit Sub
   'End If

   Call FillDataGrdData2

BEFORE_EXIT:
   'If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   'If Not mLock Is Nothing Then mLock.UnlockUI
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
   Err.Raise gErrhandler.LastErrNo, "FillDataGrdData2", gErrhandler.LastErrMsg
End Sub

Private Sub grdData4_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   'If Not mLock.LockUI Then
   '   Exit Sub
   'End If

   Call FillDataGrdData4

BEFORE_EXIT:
   'If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   'If Not mLock Is Nothing Then mLock.UnlockUI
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
   Err.Raise gErrhandler.LastErrNo, "FillDataGrdData4", gErrhandler.LastErrMsg
End Sub

Private Sub txtApprovePosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtApprovePosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtApprovePosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtdesc_model_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtdesc_model)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtdesc_model_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDesc_other_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDesc_other)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDesc_other_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDesc_part_no_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDesc_part_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDesc_part_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDesc_species_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDesc_species)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDesc_species_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDesc_type_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDesc_type)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDesc_type_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDOC_NO_Change()
On Error GoTo ErrHandle

   Dim temp As String
   
   If MainMode = Ready Then
      MainMode = Initial
      OrderMode = Initial
      DescMode = Initial
      StatusMode = Initial
      Call SetMainMode(MainMode)
      Call SetMode(Me, MainMode)
      Call SetOrderMode
      Call SetDescMode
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

Private Sub txtDoc_No_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDOC_NO)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim Errcode As Long

   If KeyCode = vbKeyReturn Then
   
      If Not CheckKeyDown_Permission(cmdDoc_no.tag, KeyCode) Then
         GoTo BEFORE_EXIT
      End If
   
      If MainMode = Initial Or MainMode = Ready Then
         If Len(Trim$(txtDOC_NO.Text)) = 0 Then
            'SendKeys "{TAB}"
         Else
            Call ClearAllData
            mDOC_NO = Trim$(txtDOC_NO.Text)
            If Not GetMainData() Then GoTo BEFORE_EXIT
               mLock.UnlockUI
               SmartTab1.Selected(0) = True
               SmartTab1.DrawImage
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
               
               '28/10/2004
               If mDOC_STATUS = CONST_DOC_STATUS_PURCHASE Or mDOC_STATUS = CONST_DOC_STATUS_CLOSE Then
                  cmdEdit.Enabled = False
                  cmdDelete.Enabled = False
               End If
               '28/10/2004
               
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

Private Sub txtEq_system_no_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEq_system_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_system_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_system_no_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtEq_system_no.Text)) > 0 Then
         If Not GetEq_System() Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_system_no_KeyDown")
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

   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtEq_system_no.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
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
   Err.Raise gErrhandler.LastErrNo, "GetEq_System", gErrhandler.LastErrMsg
End Function

Private Sub txtMake_code_Change()
On Error GoTo ErrHandle

   mMake_ID = ""
   txtMake_name.Text = ""
   mPart_ID = ""
   txtPART_CODE.Text = ""
   txtPART_NAME.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMAKE_CODE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtMAKE_CODE.Text)) > 0 Then
         If Not GetMake_Name() Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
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
   
   strServiceName = "E6_LstMake"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", Trim$(txtMAKE_CODE.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "ยี่ห้อ") Then
      GoTo BEFORE_EXIT
   End If
   
'''########################## 26/10/2004
   
'''   mMake_ID = gSASc.SASDGetValue(lngSout, "MAKE_ID[0]")
'''   txtMake_name.Text = gSASc.SASDGetValue(lngSout, "MAKE_NAME[0]")

   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   RowCount = val(sData)
   
   out_MAKE_ID = SASDGetValue(gSASc, lngSout, "MAKE_ID")
   out_MAKE_NAME = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   
   lng_MAKE_ID = 1
   lng_MAKE_NAME = 1
   
   For i = 0 To RowCount - 1
      mMakeID = Trim$(GetParam(out_MAKE_ID, lng_MAKE_ID, blnEOF))
      txtMake_name.Text = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))
   Next i

'''########################## 26/10/2004

   
   GetMake_Name = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMake_Name")
   Err.Raise gErrhandler.LastErrNo, "GetMake_Name", gErrhandler.LastErrMsg
End Function

Private Sub txtP405_Change()
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskMachineID.Text = gConstMachineFormat8
   End If
   txtP601.Text = ""
   mREPAIR_ORDER_ID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtP405.Text)) > 0 Then
         If Not MySearchP405 Then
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
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim orderStatus As String
   
   MySearchP405 = False
   
   strServiceName = "E4_SrhRepairOrder"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO", "") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO_LIKE", "") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO", Trim$(txtP405.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO_LIKE", "N") Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "อ้างถึงพ.4-05") Then
      GoTo BEFORE_EXIT
   End If

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   If lngRecordCount <= 0 Then
      GoTo BEFORE_EXIT:
   End If

   For i = 1 To lngRecordCount

      lngRow = i - 1
      orderStatus = SASDGetValue_Array(gSASc, lngSout, "REPAIR_ORDER_DOC_STATUS", lngRow)
      
      If orderStatus = gReqStatus.Open Then
         txtP601.Text = SASDGetValue_Array(gSASc, lngSout, "REPAIR_REQ_DOC_NO", lngRow)
         txtP405.Text = SASDGetValue_Array(gSASc, lngSout, "REPAIR_ORDER_DOC_NO", lngRow)
         mskMachineID.Text = Format_Machine(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow))
         mREPAIR_ORDER_ID = SASDGetValue_Array(gSASc, lngSout, "REPAIR_ORDER_ID", lngRow)
         mDOH_ID = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      Else
         MsgBox GetMsg(Load_Data_Fail, "ใบสั่งบริการปิดแล้ว"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT:
      End If
   Next i

   MySearchP405 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchP405")
   Err.Raise gErrhandler.LastErrNo, "MySearchP405", gErrhandler.LastErrMsg
End Function

Private Sub txtP608_Change()
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskMachineID.Text = gConstMachineFormat8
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtP608.Text)) > 0 Then
         If Not MySearchP608 Then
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
   
   MySearchP608 = False
   
   strServiceName = "E3_SrhServiceTable"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO", Trim$(txtP608.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO_LIKE", "N") Then
      GoTo BEFORE_EXIT
   End If
   strDohNo = mskMachineID.Text
   If Len(strDohNo) > 0 Then
      strDohNo = Format_Machine(strDohNo, False)
   Else
      strDohNo = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strDohNo) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "อ้างถึงพ.6-08") Then
      GoTo BEFORE_EXIT
   End If
   
   ServiceStatus = SASDGetValue_Array(gSASc, lngSout, "DOC_STATUS", 0)
   
   If ServiceStatus = gReqStatus.Open Then
      txtP608.Text = SASDGetValue_Array(gSASc, lngSout, "P608_NO", 0)
      mskMachineID.Text = Format_Machine(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", 0))
      mSERVICE_TABLE_ID = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_ID", 0)
      mDOH_ID = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", 0)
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
   Err.Raise gErrhandler.LastErrNo, "MySearchP608", gErrhandler.LastErrMsg
End Function

Private Sub txtPart_code_Change()
On Error GoTo ErrHandle

   mPart_ID = ""
   txtPART_NAME.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPART_CODE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtPART_CODE.Text)) > 0 Then
         If Not GetPart_Name(True, , True) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetPart_Name(Optional ByVal StatusCheck As Boolean, Optional ByRef StatusisCancel As Boolean, Optional ByVal pBlnCanNotPercCheck As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sData As String
   Dim strServiceName As String
   Dim sOptionChar As String

   GetPart_Name = False
   
   strServiceName = "E8_GetPart"
   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If (StatusCheck) Then
      If Not SASDAddVar(gSASc, lngSin, "PART_STATUS_CHECK", "Y") Then GoTo BEFORE_EXIT
   End If
   
   If (pBlnCanNotPercCheck) Then
      If Not SASDAddVar(gSASc, lngSin, "CAN_NOT_PERC_CHECK", "Y") Then GoTo BEFORE_EXIT
   End If

   If Len(mMakeID) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMAKE_CODE.Enabled Then
         txtMAKE_CODE.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", mMakeID) Then GoTo BEFORE_EXIT
   If Trim$(mPart_ID) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_ID", Trim$(mPart_ID)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", txtPART_CODE.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", "2548") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
Dim rcode As Long

   If Not SASDShow_Return_Get(gSASc, lngSout, rcode, , , "หมายเลขพัสดุ") Then
      If (rcode = RET_INVALID_PRECONDITION) Then
         StatusisCancel = True
      End If
      GoTo BEFORE_EXIT
   End If

   txtPART_CODE.Text = gSASc.SASDGetValue(lngSout, "PART_CODE")
   
   mPart_ID = gSASc.SASDGetValue(lngSout, "PART_ID")
   
   txtPART_NAME.Text = gSASc.SASDGetValue(lngSout, "PART_NAME")
   txtPART_TYPE_CODE.Text = gSASc.SASDGetValue(lngSout, "PART_TYPE_CODE")
   txtPART_TYPE_NAME.Text = gSASc.SASDGetValue(lngSout, "PART_TYPE_NAME")
   mUnit_short_name = gSASc.SASDGetValue(lngSout, "UNIT_SHORT_NAME")
   
   GetPart_Name = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPart_Name")
   Err.Raise gErrhandler.LastErrNo, "GetPart_Name", gErrhandler.LastErrMsg
End Function

Private Sub Add_Data_To_GridOrder(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_N_COL_COUNT) As String

   If optFor_repair_S.value = True Then
      mEq_system_id = -1
   End If
   
   pData(CONST_N_PART_ORDER) = txtPart_order.Text
   pData(CONST_N_MAKE_CODE) = txtMAKE_CODE.Text
   pData(CONST_N_PART_CODE) = txtPART_CODE.Text
   pData(CONST_N_PART_NAME) = txtPART_NAME.Text
   pData(CONST_N_PART_TYPE_CODE) = txtPART_TYPE_CODE.Text
   pData(CONST_N_UNIT_SHORT_NAME) = mUnit_short_name
   pData(CONST_N_QUANTITY) = Format_Number(txtQuantity.Text, 0, True)
   pData(CONST_N_PART_ID) = mPart_ID
   pData(CONST_N_EQ_SYSTEM_ID) = mEq_system_id
   pData(CONST_N_EQ_SYSTEM_CODE) = txtEq_system_no.Text
   pData(CONST_N_EQ_SYSTEM_NAME) = txtEq_system_name.Text
   pData(CONST_N_MAKE_NAME) = txtMake_name.Text
   pData(CONST_N_PART_TYPE_NAME) = txtPART_TYPE_NAME.Text
   
   If blnAdd Then
      mCArray1.Add pData
      mCGridEx1.Rebind
      grdData1.row = grdData1.ItemCount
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
      mCGridEx1.RefreshRowIndex (grdData1.row)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridOrder")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridOrder", gErrhandler.LastErrMsg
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
   
   If blnAdd Then
      mCArray2.Add pData
      mCGridEx2.Rebind
      grdData2.row = grdData2.ItemCount
   Else
      iRow = grdData1.row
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
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridDesc", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim temp_code As String
   Dim temp_sub As String
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   ValidateData = False
   
   If Len(Trim$(txtDOC_NO.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่ พ.1-04"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If txtDOC_NO.Enabled Then
         txtDOC_NO.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If mskDoc_date.Text = gConstMskDate Then
      MsgBox GetMsg(Missing_Data, "วันที่ พ.1-04"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If mskDoc_date.Enabled Then
         mskDoc_date.SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskDoc_date.Text, True, , "วันที่ พ.1-04") Then
         Me.Enabled = True
         SmartTab1.Selected(0) = True
         SmartTab1.DrawImage
         If mskDoc_date.Enabled And mskDoc_date.Visible Then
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
         
         If InStr(mskMachineID.Text, "_") > 0 Then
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
         
         If InStr(mskMachineID.Text, "_") > 0 Then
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
   
   If Len(Trim$(txtRequestPosition.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If txtRequestPosition.Enabled Then
         txtRequestPosition.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If mskDate_Request.Text = gConstMskDate Then
      MsgBox GetMsg(Missing_Data, "วันที่เบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab1.Selected(0) = True
      SmartTab1.DrawImage
      If mskDate_Request.Enabled Then
         mskDate_Request.SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskDate_Request.Text, True, , "วันที่เบิก") Then
         Me.Enabled = True
         SmartTab1.Selected(0) = True
         SmartTab1.DrawImage
         If mskDate_Request.Enabled And mskDate_Request.Visible Then
            mskDate_Request.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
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
      If Len(Trim$(txtApprovePosition.Text)) = 0 Then   '***** ตำแหน่งผู้อนุมัติ
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(0) = True
         SmartTab1.DrawImage
         If txtApprovePosition.Enabled Then
            txtApprovePosition.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      If mskDate_approve.Text = gConstMskDate Then  '***** วันที่อนุมัติ
         MsgBox GetMsg(Missing_Data, "วันที่อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab1.Selected(0) = True
         SmartTab1.DrawImage
         If mskDate_approve.Enabled Then
            mskDate_approve.SetFocus
         End If
         GoTo BEFORE_EXIT:
      Else
         If Not Validate_Date(mskDate_approve.Text, True, , "วันที่อนุมัติ") Then
            Me.Enabled = True
            SmartTab1.Selected(0) = True
            SmartTab1.DrawImage
            If mskDate_approve.Enabled And mskDate_approve.Visible Then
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
'      Case Else
'         MsgBox GetMsg(edit_Data_Fail, "ไม่สามารถแก้ไขการอนุมัติได้"), vbExclamation, MSG_TITLE_EXCLAMATION
'         Me.Enabled = True
'         If chkApprove.Enabled And chkApprove.Visible Then
'            chkApprove.SetFocus
'         End If
'         GoTo BEFORE_EXIT
      End Select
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
   
   'Validate Officer
   Call cls.AddCombo(cboRequestName, False)
   Call cls.AddCombo(cboApproveName, False)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InsertPage1() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim lngSout As Long
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sEstimate As String
Dim i As Long
Dim RowCount As Long

   InsertPage1 = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDOC_NO.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(Trim$(mskDoc_date.Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", GetBudgetYear(Trim$(mskDoc_date.Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDoc_date.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_REPAIR", CONST_FLAG_FOR_REPAIR_R) Then
         GoTo BEFORE_EXIT:
      End If
      If optFor_job_R.value = True Then
         If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_REPAIR) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mDOH_ID) Then
            GoTo BEFORE_EXIT:
         End If
         
      Else
         If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_LUBRICATE) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "SERVICE_TABLE_ID", mSERVICE_TABLE_ID) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mDOH_ID) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_REPAIR", CONST_FLAG_FOR_REPAIR_S) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_LUBRICATE) Then
         GoTo BEFORE_EXIT:
      End If
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If optSame_org_Y.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_SAME_ORG", "Y") Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "FLAG_SAME_ORG", "N") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
'   If chkReturn_old.value = 1 Then
'      If Not SASDAddVar(gSaSc, pSASD, "FLAG_RETURN_OLD", "Y") Then
'         GoTo BEFORE_EXIT:
'      End If
'   Else
'      If Not SASDAddVar(gSaSc, pSASD, "FLAG_RETURN_OLD", "N") Then
'         GoTo BEFORE_EXIT:
'      End If
'   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REQUEST_NAME", Trim$(cboRequestName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REQUEST_POSITION", Trim$(txtRequestPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REQUEST_DATE", DateDMY2YMD(Trim$(mskDate_Request.Text))) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_RETURN_OLD", "N") Then   'Default = N
      GoTo BEFORE_EXIT:
   End If
   
   If chkApprove.value = 1 Then
      Flag_approve = "Y"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_POSITION", Trim$(txtApprovePosition.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If mskDate_approve.Text <> gConstMskDate Then
         If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", DateDMY2YMD(Trim$(mskDate_approve.Text))) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", "") Then
            GoTo BEFORE_EXIT:
         End If
      End If
   Else
      Flag_approve = "N"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", "") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_POSITION", "") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_COMPONENT", FLAG_COMPONENT_NO) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_OVERHAUL", FLAG_OVERHAUL_NO) Then
      GoTo BEFORE_EXIT:
   End If

   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
      If Len(Trim$(mCArray1.data(i, CONST_N_PART_ORDER))) > 0 Then
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ORDER_N", Trim$(mCArray1.data(i, CONST_N_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", Trim$(mCArray1.data(i, CONST_N_PART_ID)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", Trim$(mCArray1.data(i, CONST_N_EQ_SYSTEM_ID)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", Format_Number(Trim$(mCArray1.data(i, CONST_N_QUANTITY)), 0, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT

   RowCount = 0
   For i = 1 To mCArray2.ItemCount
      If Len(Trim$(mCArray2.data(i, CONST_M_PART_ORDER))) > 0 Then
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ORDER_M", Trim$(mCArray2.data(i, CONST_M_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_SPECIES", Trim$(mCArray2.data(i, CONST_M_DESC_SPECIES)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_TYPE", Trim$(mCArray2.data(i, CONST_M_DESC_TYPE)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_MODEL", Trim$(mCArray2.data(i, CONST_M_DESC_MODEL)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_PART_NO", Trim$(mCArray2.data(i, CONST_M_DESC_PART_NO)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_OTHER", Trim$(mCArray2.data(i, CONST_M_DESC_OTHER)), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_M", CStr(RowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E3_InsPartReq", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mDOC_NO = Trim$(txtDOC_NO.Text)
   
   InsertPage1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPage1")
   Err.Raise gErrhandler.LastErrNo, "InsertPage1", gErrhandler.LastErrMsg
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
         cmdSave3.Visible = False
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
      cmdReturn_save.Enabled = False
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
   Err.Raise gErrhandler.LastErrNo, "SetCheckStatus", gErrhandler.LastErrMsg
End Sub

Private Function SetStatusMode() As Boolean
On Error GoTo ErrHandle

   If StatusMode = Ready Then
      If grdData3.ItemCount > 0 Then
         cmdSave3.Enabled = cBoolTag(cmdSave3.tag)
         cmdReturn_save.Enabled = cBoolTag(cmdReturn_save.tag)
         cmdCancel3.Enabled = False
         cmdCancel3.Visible = False
         txtReturn_quantity.Locked = False
      Else
         cmdSave3.Enabled = False
         cmdReturn_save.Enabled = False
         cmdCancel3.Enabled = False
         cmdCancel3.Visible = False
         txtReturn_quantity.Locked = True
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetStatusMode")
   Err.Raise gErrhandler.LastErrNo, "SetStatusMode", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "SetBCheck", gErrhandler.LastErrMsg
End Sub

Private Function UpdateStatus() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long

   UpdateStatus = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDoc_date.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_REQ_ID", mPart_Req_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mSERVICE_OPTION) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "CANCEL_REMARK", Trim$(txtReturn_remark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", "") Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
      
   If Not CallService(gSASc, "E3_UpdPartReqStatus", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateStatus")
   Err.Raise gErrhandler.LastErrNo, "UpdateStatus", gErrhandler.LastErrMsg
End Function

Private Function Updatepage1() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim lngSout As Long
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sEstimate As String
Dim i As Long
Dim RowCount As Long

   Updatepage1 = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_REQ_ID", mPart_Req_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDOC_NO.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(Trim$(mskDoc_date.Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", GetBudgetYear(Trim$(mskDoc_date.Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_REPAIR", CONST_FLAG_FOR_REPAIR_R) Then
         GoTo BEFORE_EXIT:
      End If
      If optFor_job_R.value = True Then
         If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_REPAIR) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "REPAIR_ORDER_ID", mREPAIR_ORDER_ID) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mDOH_ID) Then
            GoTo BEFORE_EXIT:
         End If
         
      Else
         If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_LUBRICATE) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "SERVICE_TABLE_ID", mSERVICE_TABLE_ID) Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mDOH_ID) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If optFor_repair_S.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_REPAIR", CONST_FLAG_FOR_REPAIR_S) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", CONST_FLAG_FOR_JOB_LUBRICATE) Then
         GoTo BEFORE_EXIT:
      End If
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If optSame_org_Y.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_SAME_ORG", "Y") Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "FLAG_SAME_ORG", "N") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
'   If chkReturn_old.value = 1 Then
'      If Not SASDAddVar(gSaSc, pSASD, "FLAG_RETURN_OLD", "Y") Then
'         GoTo BEFORE_EXIT:
'      End If
'   Else
      If Not SASDAddVar(gSASc, pSASD, "FLAG_RETURN_OLD", "N") Then
         GoTo BEFORE_EXIT:
      End If
'   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_COMPONENT", FLAG_COMPONENT_NO) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_OVERHAUL", FLAG_OVERHAUL_NO) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REQUEST_NAME", Trim$(cboRequestName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REQUEST_POSITION", Trim$(txtRequestPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REQUEST_DATE", DateDMY2YMD(Trim$(mskDate_Request.Text))) Then
      GoTo BEFORE_EXIT:
   End If

   If chkApprove.value = 1 Then
      Flag_approve = "Y"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
         GoTo BEFORE_EXIT:
      End If
      If mskDate_approve.Text <> gConstMskDate Then
         If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", DateDMY2YMD(Trim$(mskDate_approve.Text))) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", "") Then
            GoTo BEFORE_EXIT:
         End If
      End If
      If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", CONST_DOC_STATUS_APPROVE) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      Flag_approve = "N"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", "") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_POSITION", "") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", CONST_DOC_STATUS_OPEN) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then
         GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_POSITION", Trim$(txtApprovePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
      If Len(Trim$(mCArray1.data(i, CONST_N_PART_ORDER))) > 0 Then
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ORDER_N", Trim$(mCArray1.data(i, CONST_N_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", Trim$(mCArray1.data(i, CONST_N_PART_ID)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", Trim$(mCArray1.data(i, CONST_N_EQ_SYSTEM_ID)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", Format_Number(Trim$(mCArray1.data(i, CONST_N_QUANTITY)), 0, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_N", CStr(RowCount)) Then GoTo BEFORE_EXIT

   RowCount = 0
   For i = 1 To mCArray2.ItemCount
      If Len(Trim$(mCArray2.data(i, CONST_M_PART_ORDER))) > 0 Then
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ORDER_M", Trim$(mCArray2.data(i, CONST_M_PART_ORDER)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_SPECIES", Trim$(mCArray2.data(i, CONST_M_DESC_SPECIES)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_TYPE", Trim$(mCArray2.data(i, CONST_M_DESC_TYPE)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_MODEL", Trim$(mCArray2.data(i, CONST_M_DESC_MODEL)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_PART_NO", Trim$(mCArray2.data(i, CONST_M_DESC_PART_NO)), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESC_OTHER", Trim$(mCArray2.data(i, CONST_M_DESC_OTHER)), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_M", CStr(RowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E3_UpdPartReq", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mDOC_NO = Trim$(txtDOC_NO.Text)
   
   Updatepage1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePage1")
   Err.Raise gErrhandler.LastErrNo, "UpdatePage1", gErrhandler.LastErrMsg
End Function

Private Function UpdateReturn() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long

   UpdateReturn = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDoc_date.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_REQ_ID", mPart_Req_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_ID", mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_PART_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "INV_D_ID", mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_INV_D_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "UNIT_PRICE", Format_Number(mCArray4.data(grdData4.RowIndex(grdData4.row), CONST_P2_UNIT_PRICE), 2, False)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "RETURN_QUANTITY", Trim$(txtReturn_quantity.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", "") Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
      
   If Not CallService(gSASc, "E3_ReturnPartReq", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateReturn = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateReturn")
   Err.Raise gErrhandler.LastErrNo, "UpdateReturn", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "SetButtonEvent", gErrhandler.LastErrMsg
End Sub

Private Function DeletePage1() As Boolean
On Error GoTo ErrHandle
Dim mServiceName As String
Dim lngSin As Long
Dim lngSout As Long

   DeletePage1 = False
   
   mServiceName = "E3_DelPartReq"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "PART_REQ_ID", mPart_Req_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDoc_date.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If optFor_repair_R.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", "") Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If OptStock_E7.value Then
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConstSTOCK_E7) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, lngSin, "FLAG_STOCK_TYPE", gConst_STOCK_LUBRICATE) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If Not CallService(gSASc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePage1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePage1")
   Err.Raise gErrhandler.LastErrNo, "DeletePage1", gErrhandler.LastErrMsg
End Function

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

Private Sub txtQuantity_GotFocus()
On Error GoTo ErrHandle

   'Call SetReplaceFormatNumberTextBox(txtQuantity, 0, False)
   Call SetHighLightTextBox(txtQuantity)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_LostFocus()
On Error GoTo ErrHandle

   'Call SetReplaceFormatNumberTextBox(txtQuantity, 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_LostFocus")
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
   Err.Raise gErrhandler.LastErrNo, "SetEditFlagSameOrg", gErrhandler.LastErrMsg
End Sub

Private Function ChkDupInGrd() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long

   ChkDupInGrd = False
   
   For i = 0 To mCArray1.ItemCount
      For j = 0 To mCArray1.ItemCount
         If i <> j Then
            If val(mCArray1.data(i, CONST_N_PART_ORDER)) = val(mCArray1.data(j, CONST_N_PART_ORDER)) Then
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
   Err.Raise gErrhandler.LastErrNo, "ChkDupInGrd", gErrhandler.LastErrMsg
End Function

Private Function ChkDupInGrd2() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long

   ChkDupInGrd2 = False
   
   For i = 0 To mCArray2.ItemCount
      For j = 0 To mCArray2.ItemCount
         If i <> j Then
            If val(mCArray2.data(i, CONST_M_PART_ORDER)) = val(mCArray2.data(j, CONST_M_PART_ORDER)) Then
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
   Err.Raise gErrhandler.LastErrNo, "ChkDupInGrd2", gErrhandler.LastErrMsg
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
   cmdReturn_save.Enabled = cBoolTag(cmdReturn_save.tag) And bEnabled
   txtReturn_remark.Locked = Not bEnabled
   txtReturn_quantity.Locked = Not bEnabled

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableTab")
   Err.Raise gErrhandler.LastErrNo, "SetEnableTab", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAllData()
On Error GoTo ErrHandle
Dim UI As control

   For Each UI In Controls
      If TypeOf UI Is SmartTextBox Then
         If UI.name <> txtDOC_NO.name Then
            UI.Text = ""
         End If
      ElseIf TypeOf UI Is MaskEdBox Then
         If UI.name = mskMachineID.name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               mskMachineID.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               mskMachineID.Text = gConstMachineFormat8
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

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub

Private Sub SetForFrm332()
On Error GoTo ErrHandle

'''   optFor_job_L.Enabled = False
'''   optFor_job_R.Enabled = False
'''   optFor_repair_R.Enabled = False
'''   optFor_repair_S.Enabled = False
'''   txtP608.Enabled = False
'''   cmdP608.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetForFrm332")
   Err.Raise gErrhandler.LastErrNo, "SetForFrm332", gErrhandler.LastErrMsg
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
   Next i
   
   ChkDataInGrd1 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkDataInGrd1")
   Err.Raise gErrhandler.LastErrNo, "ChkDataInGrd1", gErrhandler.LastErrMsg
End Function

Public Property Let DOHNO(pStr As String)
   mDOH_NO = pStr
End Property

Public Property Let P608(pStr As String)
   mP608_No = pStr
End Property

Public Property Let bGetModelDetail(pBln As Boolean)
   mGetModelDetail = pBln
End Property

Public Property Let ModelID(pStr As String)
   mModelID = pStr
End Property

Public Property Let ModelCode(pStr As String)
   mModelCode = pStr
End Property

Public Property Let ServiceCode(pStr As String)
   mServiceCode = pStr
End Property

Public Property Let bView(pBln As Boolean)
   mView = pBln
End Property

Public Property Let P104(pStr As String)
   mP104_No = pStr
End Property

Private Sub txtRemark_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRequestPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRequestPosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRequestPosition_GotFocus")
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
      mskMachineID.Visible = True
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
      mskMachineID.Visible = True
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
      mskMachineID.Visible = False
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
   Err.Raise gErrhandler.LastErrNo, "SetModeForJob", gErrhandler.LastErrMsg
End Sub

Private Sub cboRequestName_Change()
   txtRequestPosition.Text = cboRequestName.Text2
End Sub

Private Sub cboRequestName_Click()
   txtRequestPosition.Text = cboRequestName.Text2
End Sub

Private Sub cboApproveName_Change()
   txtApprovePosition.Text = cboApproveName.Text2
End Sub

Private Sub cboApproveName_Click()
   txtApprovePosition.Text = cboApproveName.Text2
End Sub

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
   If optSame_org_Y.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "S") Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "R") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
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
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If optSame_org_N.value Then
      If Not SASDShow_Return_Get(gSASc, lngSout, , , , , True, True) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDShow_Return_Get(gSASc, lngSout, , , , , True, False) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   CheckStockBFIns = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CheckStockBFIns")
   Err.Raise gErrhandler.LastErrNo, "CheckStockBFIns", gErrhandler.LastErrMsg
End Function
