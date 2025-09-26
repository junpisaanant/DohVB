VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS421 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "LOGIN_NAME"
   ClientHeight    =   7125
   ClientLeft      =   435
   ClientTop       =   2295
   ClientWidth     =   11790
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7125
   ScaleWidth      =   11790
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fra2 
      BackColor       =   &H00E8EFE0&
      Height          =   5220
      Left            =   0
      TabIndex        =   107
      Top             =   1500
      Visible         =   0   'False
      Width           =   11700
      Begin VB.Frame Frame11 
         BackColor       =   &H00E8EFE0&
         Caption         =   "EA2"
         Height          =   1575
         Left            =   5700
         TabIndex        =   163
         Top             =   3510
         Width           =   2895
         Begin GridEX20.GridEX grdEA2 
            Height          =   1185
            Left            =   120
            TabIndex        =   75
            Top             =   240
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   2090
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
            ColumnsCount    =   1
            Column(1)       =   "frmEMSS421.frx":0000
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS421.frx":0104
            FormatStyle(2)  =   "frmEMSS421.frx":01E4
            FormatStyle(3)  =   "frmEMSS421.frx":0340
            FormatStyle(4)  =   "frmEMSS421.frx":03F0
            FormatStyle(5)  =   "frmEMSS421.frx":04A4
            FormatStyle(6)  =   "frmEMSS421.frx":057C
            ImageCount      =   0
            PrinterProperties=   "frmEMSS421.frx":0634
         End
      End
      Begin VB.CheckBox chkCollect_Owner 
         BackColor       =   &H00E8EFE0&
         Caption         =   "เก็บเงินศูนย์เครื่องจักรกลต้นสังกัด"
         Height          =   195
         Left            =   1320
         TabIndex        =   71
         Top             =   4890
         Width           =   2835
      End
      Begin VB.Frame Frame10 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ใบเบิกจ่ายอะไหล่"
         Height          =   1575
         Left            =   5700
         TabIndex        =   154
         Top             =   1860
         Width           =   2895
         Begin GridEX20.GridEX grdP104 
            Height          =   1185
            Left            =   120
            TabIndex        =   73
            Top             =   240
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   2090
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
            ColumnsCount    =   1
            Column(1)       =   "frmEMSS421.frx":080C
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS421.frx":0914
            FormatStyle(2)  =   "frmEMSS421.frx":09F4
            FormatStyle(3)  =   "frmEMSS421.frx":0B50
            FormatStyle(4)  =   "frmEMSS421.frx":0C00
            FormatStyle(5)  =   "frmEMSS421.frx":0CB4
            FormatStyle(6)  =   "frmEMSS421.frx":0D8C
            ImageCount      =   0
            PrinterProperties=   "frmEMSS421.frx":0E44
         End
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ใบสั่งงาน"
         Height          =   1575
         Left            =   5700
         TabIndex        =   153
         Top             =   160
         Width           =   2895
         Begin GridEX20.GridEX grdP405 
            Height          =   1185
            Left            =   120
            TabIndex        =   72
            Top             =   240
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   2090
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
            Column(1)       =   "frmEMSS421.frx":101C
            Column(2)       =   "frmEMSS421.frx":1124
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS421.frx":1264
            FormatStyle(2)  =   "frmEMSS421.frx":1344
            FormatStyle(3)  =   "frmEMSS421.frx":14A0
            FormatStyle(4)  =   "frmEMSS421.frx":1550
            FormatStyle(5)  =   "frmEMSS421.frx":1604
            FormatStyle(6)  =   "frmEMSS421.frx":16DC
            ImageCount      =   0
            PrinterProperties=   "frmEMSS421.frx":1794
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E8EFE0&
         Caption         =   "งานตรวจสอบออก"
         Height          =   4125
         Left            =   2820
         TabIndex        =   145
         Top             =   160
         Width           =   2820
         Begin VB.CommandButton cmdDate_Out_Repair 
            Height          =   315
            Left            =   2370
            Style           =   1  'Graphical
            TabIndex        =   63
            Top             =   540
            Width           =   365
         End
         Begin VB.Frame Frame6 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ลงชื่อผู้ตรวจสอบ"
            Height          =   1215
            Left            =   90
            TabIndex        =   146
            Top             =   1650
            Width           =   2595
            Begin EMS.SmartTextBox txtOutCheckPosition 
               Height          =   315
               Left            =   720
               TabIndex        =   67
               Top             =   720
               Width           =   1780
               _ExtentX        =   3149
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
            Begin EMS.ComboSelect cboOutCheckName 
               Height          =   315
               Left            =   90
               TabIndex        =   66
               Top             =   300
               Width           =   2430
               _ExtentX        =   4286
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
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   75
               TabIndex        =   147
               Top             =   780
               Width           =   600
            End
         End
         Begin EMS.SmartTextBox txtOut_Meter 
            Height          =   315
            Left            =   1200
            TabIndex        =   64
            Top             =   900
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   9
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
         Begin EMS.SmartTextBox txtOutBossPosition 
            Height          =   315
            Left            =   780
            TabIndex        =   69
            Top             =   3390
            Width           =   1920
            _ExtentX        =   3387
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
         Begin MSMask.MaskEdBox mskDate_Out_Repair 
            Height          =   315
            Left            =   1200
            TabIndex        =   62
            Top             =   540
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOut_Total 
            Height          =   315
            Left            =   1200
            TabIndex        =   65
            Top             =   1260
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   9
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
         Begin EMS.ComboSelect cboOutBossName 
            Height          =   315
            Left            =   570
            TabIndex        =   68
            Top             =   3000
            Width           =   2150
            _ExtentX        =   3784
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
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "มิเตอร์สะสม"
            Height          =   195
            Left            =   315
            TabIndex        =   161
            Top             =   1320
            Width           =   825
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ซ่อมเสร็จ"
            Height          =   195
            Left            =   195
            TabIndex        =   152
            Top             =   600
            Width           =   960
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "มิเตอร์ซ่อมเสร็จ"
            Height          =   195
            Left            =   45
            TabIndex        =   151
            Top             =   960
            Width           =   1110
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   135
            TabIndex        =   150
            Top             =   3450
            Width           =   600
         End
         Begin VB.Label Label20 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าฝ่าย/งานอำนวยการและแผน"
            Height          =   195
            Left            =   120
            TabIndex        =   149
            Top             =   3750
            Width           =   2535
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            Height          =   195
            Left            =   135
            TabIndex        =   148
            Top             =   3060
            Width           =   360
         End
      End
      Begin VB.ComboBox cboRepair_Type 
         Height          =   315
         ItemData        =   "frmEMSS421.frx":196C
         Left            =   1320
         List            =   "frmEMSS421.frx":1994
         TabIndex        =   70
         Top             =   4500
         Width           =   2895
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ค่าซ่อมจริง"
         Height          =   2835
         Left            =   8680
         TabIndex        =   135
         Top             =   160
         Width           =   2895
         Begin VB.CommandButton cmdFactory 
            Caption         =   $"frmEMSS421.frx":1A8B
            Height          =   465
            Left            =   120
            TabIndex        =   78
            Top             =   2310
            Width           =   735
         End
         Begin GridEX20.GridEX grdEXP 
            Height          =   2055
            Left            =   120
            TabIndex        =   76
            Top             =   240
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   3625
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
            Column(1)       =   "frmEMSS421.frx":1A9D
            Column(2)       =   "frmEMSS421.frx":1BE9
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS421.frx":1CE1
            FormatStyle(2)  =   "frmEMSS421.frx":1DC1
            FormatStyle(3)  =   "frmEMSS421.frx":1F1D
            FormatStyle(4)  =   "frmEMSS421.frx":1FCD
            FormatStyle(5)  =   "frmEMSS421.frx":2081
            FormatStyle(6)  =   "frmEMSS421.frx":2159
            ImageCount      =   0
            PrinterProperties=   "frmEMSS421.frx":2211
         End
         Begin EMS.SmartTextBox txtTotal 
            Height          =   315
            Left            =   1320
            TabIndex        =   77
            TabStop         =   0   'False
            Top             =   2400
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   -2147483637
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   9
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
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รวม"
            Height          =   195
            Left            =   960
            TabIndex        =   136
            Top             =   2430
            Width           =   285
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E8EFE0&
         Caption         =   "งานตรวจสอบเข้า"
         Height          =   4125
         Left            =   90
         TabIndex        =   127
         Top             =   160
         Width           =   2685
         Begin VB.CheckBox chkUsable 
            BackColor       =   &H00E8EFE0&
            Caption         =   "สามารถใช้งานได้"
            Height          =   195
            Left            =   1080
            TabIndex        =   53
            Top             =   270
            Width           =   1515
         End
         Begin VB.CommandButton cmdDate_In_Repair 
            Height          =   315
            Left            =   2250
            Style           =   1  'Graphical
            TabIndex        =   55
            Top             =   540
            Width           =   365
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ลงชื่อผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   1215
            Left            =   90
            TabIndex        =   130
            Top             =   1650
            Width           =   2505
            Begin EMS.SmartTextBox txtInCheckPosition 
               Height          =   315
               Left            =   720
               TabIndex        =   59
               Top             =   720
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
            Begin EMS.ComboSelect cboInCheckName 
               Height          =   315
               Left            =   90
               TabIndex        =   58
               Top             =   300
               Width           =   2340
               _ExtentX        =   4128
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
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   75
               TabIndex        =   131
               Top             =   780
               Width           =   600
            End
         End
         Begin EMS.SmartTextBox txtIn_Meter 
            Height          =   315
            Left            =   1080
            TabIndex        =   56
            Top             =   900
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   9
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
         Begin EMS.SmartTextBox txtInBossPosition 
            Height          =   315
            Left            =   780
            TabIndex        =   61
            Top             =   3360
            Width           =   1800
            _ExtentX        =   3175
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
         Begin MSMask.MaskEdBox mskDate_In_Repair 
            Height          =   315
            Left            =   1080
            TabIndex        =   54
            Top             =   540
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtIn_Total 
            Height          =   315
            Left            =   1080
            TabIndex        =   57
            Top             =   1260
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   9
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
         Begin EMS.ComboSelect cboInBossName 
            Height          =   315
            Left            =   510
            TabIndex        =   60
            Top             =   2970
            Width           =   2070
            _ExtentX        =   3651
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
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "มิเตอร์สะสม"
            Height          =   195
            Left            =   210
            TabIndex        =   160
            Top             =   1320
            Width           =   825
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            Height          =   195
            Left            =   105
            TabIndex        =   134
            Top             =   3030
            Width           =   360
         End
         Begin VB.Label Label33 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อหัวหน้าฝ่าย/งานซ่อม"
            Height          =   195
            Left            =   390
            TabIndex        =   133
            Top             =   3720
            Width           =   1815
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   105
            TabIndex        =   132
            Top             =   3420
            Width           =   600
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "มิเตอร์เข้าซ่อม"
            Height          =   195
            Left            =   30
            TabIndex        =   129
            Top             =   960
            Width           =   1005
         End
         Begin VB.Label lblDate21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เข้าซ่อม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   128
            Top             =   600
            Width           =   855
         End
      End
      Begin VB.CheckBox chkDoc_Status 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ปิดงาน"
         Height          =   195
         Left            =   8680
         TabIndex        =   79
         Top             =   3110
         Width           =   795
      End
      Begin VB.OptionButton optObstacle_N 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ยกเลิกการซ่อม"
         Height          =   315
         Left            =   10200
         TabIndex        =   81
         Top             =   3060
         Visible         =   0   'False
         Width           =   1395
      End
      Begin VB.OptionButton optObstacle_Y 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ซ่อม"
         Height          =   315
         Left            =   9600
         TabIndex        =   80
         Top             =   3060
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Frame fraCloseJob 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ลงชื่อ ชค.ทล.,วค.ศท.,ชปท."
         ForeColor       =   &H00000000&
         Height          =   1725
         Left            =   8680
         TabIndex        =   137
         Top             =   3360
         Width           =   2895
         Begin VB.CommandButton cmdDate_close_Y 
            Height          =   315
            Left            =   1970
            Style           =   1  'Graphical
            TabIndex        =   85
            Top             =   1140
            Visible         =   0   'False
            Width           =   365
         End
         Begin EMS.SmartTextBox txtPosition_Y 
            Height          =   315
            Left            =   780
            TabIndex        =   83
            Top             =   780
            Width           =   2000
            _ExtentX        =   3519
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
         Begin MSMask.MaskEdBox mskDate_Close_y 
            Height          =   315
            Left            =   780
            TabIndex        =   84
            Top             =   1140
            Visible         =   0   'False
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboClose_Y 
            Height          =   315
            Left            =   100
            TabIndex        =   82
            Top             =   360
            Width           =   2680
            _ExtentX        =   4736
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
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   100
            TabIndex        =   139
            Top             =   840
            Width           =   600
         End
         Begin VB.Label lblDate23 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   385
            TabIndex        =   138
            Top             =   1200
            Visible         =   0   'False
            Width           =   315
         End
      End
      Begin VB.Frame fraCancelJob 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อุปสรรค"
         ForeColor       =   &H00FF0000&
         Height          =   1725
         Left            =   8680
         TabIndex        =   155
         Top             =   3360
         Visible         =   0   'False
         Width           =   2895
         Begin VB.CommandButton cmdDate_close 
            Height          =   300
            Left            =   2310
            Style           =   1  'Graphical
            TabIndex        =   90
            Top             =   1320
            Width           =   315
         End
         Begin EMS.SmartTextBox txtObstacle 
            Height          =   315
            Left            =   180
            TabIndex        =   86
            Top             =   240
            Width           =   2625
            _ExtentX        =   4630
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
         Begin MSMask.MaskEdBox mskDate_Close 
            Height          =   300
            Left            =   1140
            TabIndex        =   89
            Top             =   1320
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtClosePosition 
            Height          =   315
            Left            =   1110
            TabIndex        =   88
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
         Begin EMS.ComboSelect cboCloseName 
            Height          =   315
            Left            =   480
            TabIndex        =   87
            Top             =   600
            Width           =   2340
            _ExtentX        =   4128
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
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   159
            Top             =   960
            Width           =   600
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   157
            Top             =   1320
            Width           =   315
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   156
            Top             =   630
            Width           =   360
         End
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   108
         Top             =   4560
         Width           =   1125
      End
   End
   Begin VB.Frame fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   5220
      Left            =   0
      TabIndex        =   111
      Top             =   1500
      Width           =   11700
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้อนุมัติให้ซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   1455
         Left            =   8520
         TabIndex        =   118
         Top             =   3240
         Width           =   3015
         Begin VB.CommandButton cmdDate_Approve 
            Height          =   315
            Left            =   1920
            Style           =   1  'Graphical
            TabIndex        =   52
            Top             =   1080
            Visible         =   0   'False
            Width           =   375
         End
         Begin EMS.SmartTextBox txtApprovePosition 
            Height          =   315
            Left            =   770
            TabIndex        =   50
            Top             =   720
            Width           =   2160
            _ExtentX        =   3810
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
         Begin MSMask.MaskEdBox mskDate_Approve 
            Height          =   315
            Left            =   770
            TabIndex        =   51
            Top             =   1080
            Visible         =   0   'False
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboApproveName 
            Height          =   315
            Left            =   100
            TabIndex        =   49
            Top             =   300
            Width           =   2830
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
         Begin VB.Label lblDate12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   405
            TabIndex        =   121
            Top             =   1140
            Visible         =   0   'False
            Width           =   315
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   119
            Top             =   780
            Width           =   600
         End
      End
      Begin VB.Frame Frame8 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ผู้ทำรายงาน"
         Height          =   1455
         Left            =   4640
         TabIndex        =   116
         Top             =   3240
         Width           =   3015
         Begin VB.CommandButton cmdDate_Report 
            Height          =   315
            Left            =   1940
            Style           =   1  'Graphical
            TabIndex        =   47
            Top             =   1080
            Width           =   375
         End
         Begin EMS.SmartTextBox txtReportPosition 
            Height          =   315
            Left            =   765
            TabIndex        =   45
            Top             =   720
            Width           =   2160
            _ExtentX        =   3810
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
         Begin MSMask.MaskEdBox mskDate_Report 
            Height          =   315
            Left            =   760
            TabIndex        =   46
            Top             =   1080
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboReportName 
            Height          =   315
            Left            =   100
            TabIndex        =   44
            Top             =   330
            Width           =   2830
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
         Begin VB.Label lblDate11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   195
            Left            =   405
            TabIndex        =   120
            Top             =   1133
            Width           =   315
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   120
            TabIndex        =   117
            Top             =   780
            Width           =   600
         End
      End
      Begin EMS.SmartTextBox txtMeter_Check 
         Height          =   315
         Left            =   1800
         TabIndex        =   42
         Top             =   3990
         Width           =   1335
         _ExtentX        =   2355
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
      Begin EMS.SmartTextBox txtEd2_No_In 
         Height          =   315
         Left            =   1800
         TabIndex        =   40
         Top             =   3270
         Width           =   1935
         _ExtentX        =   3413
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
      Begin EMS.SmartTextBox txtEd2_No_Out 
         Height          =   315
         Left            =   1800
         TabIndex        =   41
         Top             =   3630
         Width           =   1935
         _ExtentX        =   3413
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
      Begin EMS.SmartTextBox txtCreate_User 
         Height          =   315
         Left            =   720
         TabIndex        =   74
         TabStop         =   0   'False
         Top             =   4800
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtCreate_Date 
         Height          =   315
         Left            =   3300
         TabIndex        =   99
         TabStop         =   0   'False
         Top             =   4800
         Width           =   1965
         _ExtentX        =   3466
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
      Begin EMS.SmartTextBox txtUpdate_User 
         Height          =   315
         Left            =   6480
         TabIndex        =   100
         TabStop         =   0   'False
         Top             =   4800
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtUpdate_Date 
         Height          =   315
         Left            =   9360
         TabIndex        =   101
         TabStop         =   0   'False
         Top             =   4800
         Width           =   2055
         _ExtentX        =   3625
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
      Begin VB.CheckBox chkApprove 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อนุมัติ"
         Height          =   300
         Left            =   7710
         TabIndex        =   48
         Top             =   3240
         Width           =   795
      End
      Begin EMS.ComboSelect cboDriverName 
         Height          =   315
         Left            =   1800
         TabIndex        =   43
         Top             =   4350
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
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Height          =   3075
         Left            =   120
         TabIndex        =   112
         Top             =   100
         Width           =   11415
         Begin VB.CommandButton cmdDel_Eq 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   39
            Top             =   2660
            Width           =   1185
         End
         Begin VB.CommandButton cmdEdit_Eq 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   38
            Top             =   2310
            Width           =   1185
         End
         Begin VB.CommandButton cmdAdd_Eq 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   37
            Top             =   1985
            Width           =   1185
         End
         Begin VB.CommandButton cmdEq_Sysytem_Code 
            Caption         =   "..."
            Height          =   315
            Left            =   2940
            TabIndex        =   34
            Top             =   2310
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEq_System_Code 
            Height          =   315
            Left            =   1920
            TabIndex        =   33
            Top             =   2310
            Width           =   975
            _ExtentX        =   1720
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
         Begin EMS.SmartTextBox txtEstimate_Expense 
            Height          =   315
            Left            =   1920
            TabIndex        =   36
            Top             =   2660
            Width           =   1380
            _ExtentX        =   2434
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
         Begin EMS.SmartTextBox txtEq_System_Name 
            Height          =   315
            Left            =   4560
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   2310
            Width           =   4935
            _ExtentX        =   8705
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
         Begin GridEX20.GridEX grdRepair 
            Height          =   1760
            Left            =   120
            TabIndex        =   31
            Top             =   180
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
            ColumnsCount    =   5
            Column(1)       =   "frmEMSS421.frx":23E9
            Column(2)       =   "frmEMSS421.frx":250D
            Column(3)       =   "frmEMSS421.frx":2625
            Column(4)       =   "frmEMSS421.frx":2725
            Column(5)       =   "frmEMSS421.frx":2A01
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS421.frx":2B11
            FormatStyle(2)  =   "frmEMSS421.frx":2BF1
            FormatStyle(3)  =   "frmEMSS421.frx":2D4D
            FormatStyle(4)  =   "frmEMSS421.frx":2DFD
            FormatStyle(5)  =   "frmEMSS421.frx":2EB1
            FormatStyle(6)  =   "frmEMSS421.frx":2F89
            ImageCount      =   0
            PrinterProperties=   "frmEMSS421.frx":3041
         End
         Begin EMS.SmartTextBox txtRepair_Desc 
            Height          =   315
            Left            =   1920
            TabIndex        =   32
            Top             =   1970
            Width           =   7575
            _ExtentX        =   13361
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการที่ตรวจสอบ/ซ่อม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   195
            TabIndex        =   123
            Top             =   2030
            Width           =   1680
         End
         Begin VB.Label Label44 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประมาณราคาค่าซ่อม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   465
            TabIndex        =   115
            Top             =   2720
            Width           =   1410
         End
         Begin VB.Label lblSysCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสระบบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1215
            TabIndex        =   114
            Top             =   2370
            Width           =   660
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ส่วนหรือระบบ"
            Height          =   195
            Left            =   3555
            TabIndex        =   113
            Top             =   2370
            Width           =   960
         End
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   225
         TabIndex        =   144
         Top             =   4860
         Width           =   435
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2625
         TabIndex        =   143
         Top             =   4860
         Width           =   645
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8430
         TabIndex        =   142
         Top             =   4860
         Width           =   885
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5760
         TabIndex        =   141
         Top             =   4860
         Width           =   675
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพ.ขับ/ควบคุม"
         Height          =   195
         Left            =   555
         TabIndex        =   140
         Top             =   4410
         Width           =   1140
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ED2 ออก"
         Height          =   195
         Left            =   1050
         TabIndex        =   126
         Top             =   3690
         Width           =   645
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ED2 เข้า"
         Height          =   195
         Left            =   1095
         TabIndex        =   125
         Top             =   3330
         Width           =   600
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "มิเตอร์เมื่อตรวจสอบ"
         Height          =   195
         Left            =   300
         TabIndex        =   124
         Top             =   4050
         Width           =   1395
      End
   End
   Begin VB.Frame fraSwap3 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   4650
      TabIndex        =   171
      Top             =   600
      Width           =   3555
      Begin VB.CommandButton cmdF126 
         Caption         =   "..."
         Height          =   315
         Left            =   3105
         TabIndex        =   172
         Top             =   30
         Width           =   365
      End
      Begin EMS.SmartTextBox txtF126No 
         Height          =   315
         Left            =   1260
         TabIndex        =   173
         TabStop         =   0   'False
         Top             =   30
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label lblF126 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบโอนย้าย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   45
         TabIndex        =   174
         Top             =   90
         Width           =   1125
      End
   End
   Begin VB.CheckBox chkOpenReq 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ห้ามจัดทำ พ.6-01"
      Height          =   195
      Left            =   7260
      TabIndex        =   17
      Top             =   690
      Width           =   1665
   End
   Begin VB.CheckBox chkComponent 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เปลี่ยน Component"
      Height          =   195
      Left            =   5400
      TabIndex        =   16
      Top             =   690
      Width           =   1665
   End
   Begin VB.OptionButton optRepairType 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ซ่อมทั่วไป"
      Height          =   255
      Index           =   0
      Left            =   90
      TabIndex        =   13
      Top             =   690
      Width           =   1035
   End
   Begin VB.OptionButton optRepairType 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ซ่อมปรับปรุงสภาพ"
      Height          =   255
      Index           =   1
      Left            =   1230
      TabIndex        =   14
      Top             =   690
      Width           =   1575
   End
   Begin VB.OptionButton optRepairType 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ซ่อม Component"
      Height          =   255
      Index           =   2
      Left            =   2910
      TabIndex        =   15
      Top             =   690
      Width           =   1575
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   315
      Left            =   90
      TabIndex        =   91
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   315
      Left            =   1230
      TabIndex        =   92
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   315
      Left            =   2370
      TabIndex        =   93
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   315
      Left            =   3510
      TabIndex        =   94
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   315
      Left            =   4650
      TabIndex        =   95
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   315
      Left            =   9420
      TabIndex        =   96
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdP601 
      Caption         =   "..."
      Height          =   315
      Left            =   11340
      TabIndex        =   12
      Top             =   240
      Width           =   365
   End
   Begin VB.CommandButton cmdOrg_Id_Operate 
      Caption         =   "..."
      Height          =   315
      Left            =   4840
      TabIndex        =   5
      Top             =   240
      Width           =   365
   End
   Begin VB.CommandButton cmdMachineID 
      Caption         =   "..."
      Height          =   300
      Left            =   1350
      TabIndex        =   1
      Top             =   240
      Width           =   315
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   315
      Left            =   10600
      TabIndex        =   98
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdDate_Work 
      Height          =   315
      Left            =   9350
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   240
      Width           =   365
   End
   Begin EMS.SmartTextBox txtPresent_Name 
      Height          =   315
      Left            =   5400
      TabIndex        =   6
      Top             =   240
      Width           =   1755
      _ExtentX        =   3096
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
   Begin EMS.SmartTextBox txtDoc_Id 
      Height          =   315
      Left            =   9780
      TabIndex        =   11
      Top             =   240
      Width           =   1545
      _ExtentX        =   2725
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
      Left            =   7830
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   240
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   556
      Alignment       =   1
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
   Begin EMS.SmartTextBox txtMachineBrand 
      Height          =   315
      Left            =   1680
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   240
      Width           =   1155
      _ExtentX        =   2037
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
   Begin EMS.SmartTextBox txtMachineRelease 
      Height          =   315
      Left            =   2850
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   240
      Width           =   1125
      _ExtentX        =   1984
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
   Begin MSMask.MaskEdBox mskDate 
      Height          =   315
      Index           =   0
      Left            =   8220
      TabIndex        =   9
      Top             =   240
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   556
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox mskOrgCode 
      Height          =   315
      Left            =   4020
      TabIndex        =   4
      Top             =   240
      Width           =   795
      _ExtentX        =   1402
      _ExtentY        =   556
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   6
      Mask            =   "###-##"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MskMachineID 
      Height          =   315
      Left            =   90
      TabIndex        =   0
      Top             =   240
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   556
      _Version        =   393216
      Appearance      =   0
      PromptChar      =   "_"
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   30
      TabIndex        =   158
      Top             =   1110
      Width           =   3525
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   0
         TabIndex        =   30
         Top             =   0
         Width           =   3225
         _ExtentX        =   5689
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
   Begin EMS.SmartTextBox txtBudgetYear 
      Height          =   315
      Left            =   7230
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   240
      Width           =   585
      _ExtentX        =   1032
      _ExtentY        =   556
      Alignment       =   1
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      Enabled         =   0   'False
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
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   315
      Left            =   10600
      TabIndex        =   97
      Top             =   6750
      Width           =   1100
   End
   Begin VB.Frame fraSwap1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   465
      Left            =   3660
      TabIndex        =   18
      Top             =   990
      Width           =   8020
      Begin VB.CommandButton cmdMachineNo 
         Caption         =   "..."
         Height          =   315
         Left            =   7620
         TabIndex        =   23
         Top             =   90
         Visible         =   0   'False
         Width           =   365
      End
      Begin EMS.SmartTextBox txtEngIDFr 
         Height          =   315
         Left            =   2655
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   90
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
      Begin EMS.SmartTextBox txtEngIDTo 
         Height          =   315
         Left            =   4230
         TabIndex        =   21
         Top             =   90
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin MSMask.MaskEdBox mskMachineNoOld 
         Height          =   315
         Left            =   6330
         TabIndex        =   22
         Top             =   90
         Visible         =   0   'False
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin VB.CheckBox chkChange_Engine 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เปลี่ยนหมายเลขเครื่องยนต์"
         Height          =   225
         Left            =   60
         TabIndex        =   19
         Top             =   120
         Width           =   2235
      End
      Begin VB.Label lblEngOld 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เดิมเป็นของ"
         Height          =   195
         Left            =   5460
         TabIndex        =   168
         Top             =   150
         Visible         =   0   'False
         Width           =   840
      End
      Begin VB.Label lblEngIDTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เป็น"
         Height          =   195
         Left            =   3885
         TabIndex        =   165
         Top             =   150
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.Label lblEngIDFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จาก"
         Height          =   195
         Left            =   2340
         TabIndex        =   164
         Top             =   150
         Visible         =   0   'False
         Width           =   270
      End
   End
   Begin VB.Frame fraSwap2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   465
      Left            =   3660
      TabIndex        =   24
      Top             =   990
      Width           =   7965
      Begin VB.CommandButton cmdPart 
         Caption         =   "..."
         Height          =   300
         Left            =   2205
         TabIndex        =   26
         Top             =   127
         Width           =   315
      End
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   2565
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   150
         Width           =   2100
         _ExtentX        =   3704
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
      Begin EMS.SmartTextBox txtQuantity 
         Height          =   315
         Left            =   5280
         TabIndex        =   28
         Top             =   120
         Width           =   915
         _ExtentX        =   1614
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
      Begin EMS.SmartTextBox txtPartCode 
         Height          =   315
         Left            =   1050
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   120
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtUnitName 
         Height          =   315
         Left            =   6960
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   120
         Width           =   915
         _ExtentX        =   1614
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
      Begin VB.Label Label36 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยนับ"
         Height          =   195
         Left            =   6300
         TabIndex        =   169
         Top             =   180
         Width           =   645
      End
      Begin VB.Label lblPart 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   -180
         TabIndex        =   167
         Top             =   180
         Width           =   1200
      End
      Begin VB.Label lblQuantity 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4770
         TabIndex        =   166
         Top             =   180
         Width           =   495
      End
   End
   Begin VB.Label lblDocStatus 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "สถานะ -"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   9540
      TabIndex        =   170
      Top             =   660
      Width           =   555
   End
   Begin VB.Label Label29 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ปีงบ"
      Height          =   195
      Left            =   7440
      TabIndex        =   162
      Top             =   0
      Width           =   285
   End
   Begin VB.Label lblDate0 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่พ.6-01"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   8220
      TabIndex        =   122
      Top             =   0
      Width           =   780
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ยี่ห้อ"
      Height          =   195
      Left            =   1740
      TabIndex        =   110
      Top             =   0
      Width           =   300
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "รุ่น"
      Height          =   195
      Left            =   2910
      TabIndex        =   109
      Top             =   0
      Width           =   210
   End
   Begin VB.Label Label15 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "งวด"
      Height          =   255
      Left            =   7830
      TabIndex        =   106
      Top             =   0
      Width           =   375
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เลขที่พ.6-01"
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   10020
      TabIndex        =   105
      Top             =   0
      Width           =   825
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เสนอ(ผส.ทล,ผศ.ศท.,ผศ.สพ.ฯลฯ)"
      Height          =   195
      Left            =   4980
      TabIndex        =   104
      Top             =   0
      Width           =   2325
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เครื่องจักรกลอยู่ที่"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   3570
      TabIndex        =   103
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "หมายเลขเครื่องจักรกล"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   120
      TabIndex        =   102
      Top             =   0
      Width           =   1560
   End
End
Attribute VB_Name = "frmEMSS421"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS421"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "ใบรายงานขอซ่อมเครื่องจักรกล/ยานพาหนะ/อุปกรณ์"

Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"

Private Const CONST_REPAIR_REQ_TYPE_REPAIR = "R"
Private Const CONST_REPAIR_REQ_TYPE_OVERHAUL = "O"
Private Const CONST_REPAIR_REQ_TYPE_COMPONENT = "C"

Private Const BLACK_COLOR = &H0
Private Const BLUE_COLOR = &HFF0000

Private Const CONST_REPAIR_COL_COUNT = 6
Private Const CONST_REPAIR_NUMBER = 0
Private Const CONST_REPAIR_DESC = 1
Private Const CONST_REPAIR_EQ_SYSTEM_ID = 2
Private Const CONST_REPAIR_EQ_SYSTEM_CODE = 3
Private Const CONST_REPAIR_EQ_SYSTEM_NAME = 4
Private Const CONST_REPAIR_ESTIMATE_EXPENSE = 5

Private Const CONST_P405_COL_COUNT = 3
Private Const CONST_P405_DOC_ID = 0
Private Const CONST_P405_DOC_NO = 1
Private Const CONST_DOC_STATUS = 2

Private Const CONST_P104_COL_COUNT = 3
Private Const CONST_P104_DOC_ID = 0
Private Const CONST_P104_DOC_NO = 1
Private Const CONST_P104_DOC_STATUS = 2

Private Const CONST_EXP_COL_COUNT = 4
Private Const CONST_EXP_EQ_SYSTEM_ID = 0
Private Const CONST_EXP_EQ_SYSTEM_CODE = 1
Private Const CONST_EXP_EQ_SYSTEM_NAME = 2
Private Const CONST_EXP_EXP_AMOUNT = 3

Private Const CONST_EA2_COL_COUNT = 3
Private Const CONST_EA2_DOC_ID = 0
Private Const CONST_EA2_DOC_NO = 1
Private Const CONST_EA2_DOC_STATUS = 2

Private mCArray1 As CGrdArray
Private mCArray2 As CGrdArray
Private mCArray3 As CGrdArray
Private mCArray4 As CGrdArray
Private mCArray5 As CGrdArray

Private mCGridEx1 As CGridEX
Private mCGridEx2 As CGridEX
Private mCGridEx3 As CGridEX
Private mCGridEx4 As CGridEX
Private mCGridEx5 As CGridEX

Private MainMode As Enum_ScrMode
Private RepairMode As Enum_ScrMode

Private blnIsEditMode As Boolean

Private REPAIR_REQ_ID As String
Private ORG_CODE_SCODE As String
Private ORG_NAME As String
Private BUDGET_YEAR As String
Private ORG_ID As String
Private DOC_NO As String
Private DOC_DATE As String
Private DOH_ID_OLD As String
Private DOH_NO_OLD As String
Private DOH_ID_NEW As String
Private DOH_NO_NEW As String
Private EQ_MAKE_CODE As String
Private EQ_MODEL_CODE  As String
Private ORG_ID_OPERATE As String
Private ORG_NAME_OPERATE As String
Private CLOSE_POSITION As String
Private EQUIP_NAME As String
Private REPAIR_TYPE_ID As String
Private RENT_ORG_ID As String
Private OrgID As String
Private EQ_SYSTEM_ID As String
Private mPassData As Boolean
Private mDoh_No431 As String
Private mOrg_No431 As String
Private mOrg_ID431 As String
Private flagUpdate_Date As Boolean
Private mDOC_STATUS As String
Private mEngineDOH_ID_Old As String
Private mCompPartID As String
Private mRepairTypeOverhaulID As Long
Private mRepairTypeComponentID As Long
Private mDocSTATUS As String
Private mCheckEC1 As String
Private mCheckDisposal As String

Private mTransID As String
Private mPartID As String
Private mTransOrderN As String

Private mGetRepairReqOption As String
Private mCompStatus As String
Private mServiceOption As String
Private mWarning As Boolean
Private bFromMenu As Boolean

Public Property Let SetIsWarning(pData As Boolean)
    mWarning = pData
End Property

Public Property Let SetFromMenu(pData As Boolean)
   bFromMenu = pData
End Property

Public Property Let SetRepairReqID(pData As String)
    REPAIR_REQ_ID = pData
End Property

Public Property Let Org_ID431(ByVal pData As String)
On Error GoTo ErrHandle
   
   mOrg_ID431 = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_Org_ID431")
   err.Raise gErrhandler.LastErrNo, "PropLet_Org_ID431", gErrhandler.LastErrMsg
End Property

Public Property Let Org_No431(ByVal pData As String)
On Error GoTo ErrHandle
   
   mOrg_No431 = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_Org_No431")
   err.Raise gErrhandler.LastErrNo, "PropLet_Org_No431", gErrhandler.LastErrMsg
End Property

Public Property Let Doh_No431(ByVal pData As String)
On Error GoTo ErrHandle
   
   mDoh_No431 = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_Doh_No431")
   err.Raise gErrhandler.LastErrNo, "PropLet_Doh_No431", gErrhandler.LastErrMsg
End Property

Public Property Let ReportArray(ByVal pData As CGrdArray)
On Error GoTo ErrHandle
   
   Set mCArray1 = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_ReportArray")
   err.Raise gErrhandler.LastErrNo, "PropLet_ReportArray", gErrhandler.LastErrMsg
End Property

Public Property Let PassData(ByVal pData As Boolean)
On Error GoTo ErrHandle
   
   mPassData = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_PassData")
   err.Raise gErrhandler.LastErrNo, "PropLet_PassData", gErrhandler.LastErrMsg
End Property

Private Sub chkApprove_Click()
On Error GoTo ErrHandle

   If chkApprove.value = 1 Then
      lblDate12.Visible = True
      mskDate_Approve.Visible = True
      cmdDate_Approve.Visible = True
   Else
      lblDate12.Visible = False
      mskDate_Approve.Visible = False
      cmdDate_Approve.Visible = False
   End If
   
   mskDate_Approve.Text = gConstMskDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkChange_Engine_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate_MskMachine(MskMachineID, True, "หมายเลขเครื่องจักรกล") Then
      chkChange_Engine.value = 0
      Me.Enabled = True
      If MskMachineID.Enabled Then
         MskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If chkChange_Engine.value = 1 Then
      '************** Load หมายเลยเครื่องยนต์เก่า
      If Len(Trim$(txtEngIDFr.Text)) = 0 Then
         If Not GetEngineNum Then
            chkChange_Engine.value = 0
            GoTo BEFORE_EXIT:
         End If
      End If
      lblEngIDFr.Visible = True
      txtEngIDFr.Visible = True
      lblEngIDTo.Visible = True
      txtEngIDTo.Visible = True
      lblEngOld.Visible = True
      mskMachineNoOld.Visible = True
      cmdMachineNo.Visible = True
      
   Else
      lblEngOld.Visible = False
      lblEngIDFr.Visible = False
      txtEngIDFr.Visible = False
      lblEngIDTo.Visible = False
      txtEngIDTo.Visible = False
      lblEngOld.Visible = False
      mskMachineNoOld.Visible = False
      cmdMachineNo.Visible = False
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkChange_Engine_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkComponent_Click()
On Error GoTo ErrHandle

   If chkComponent.value = 1 Then
      fraSwap1.Visible = True
      chkChange_Engine.Enabled = True
      chkChange_Engine.value = 0
   Else
      fraSwap1.Visible = False
      chkChange_Engine.Enabled = False
      chkChange_Engine.value = 0
      lblEngOld.Visible = False
      lblEngIDFr.Visible = False
      txtEngIDFr.Visible = False
      lblEngIDTo.Visible = False
      txtEngIDTo.Visible = False
      lblEngOld.Visible = False
      mskMachineNoOld.Visible = False
      cmdMachineNo.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkComponent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Eq_Click()
On Error GoTo ErrHandle

   RepairMode = Add
   cmdEq_Sysytem_Code.Enabled = True
   Call ClearDataRepair_Detail
   Call Case_AddDataRepair
   Call SetTextRepair(True)
   cmdEq_Sysytem_Code.Enabled = True
   grdRepair.Enabled = False
   mLock.UnlockUI
   If txtRepair_Desc.Enabled Then txtRepair_Desc.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Eq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Approve_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_Approve)
   With mskDate_Approve
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Approve_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_close_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_Close)
   With mskDate_Close
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_close_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_close_Y_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_Close_y)
   With cmdDate_close_Y
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_close_Y_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_In_Repair_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_In_Repair)
   
   With mskDate_In_Repair
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_In_Repair_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Out_Repair_Click()
On Error GoTo ErrHandle
Dim mYear As String
Dim mDay As String
Dim mMonth As String

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate_Out_Repair)
   
   If mskDate_Out_Repair = gConstMskDate Then
      txtOut_Meter.Text = ""
      txtOut_Total.Text = ""
      GoTo BEFORE_EXIT:
   End If
   
   If optRepairType(2).value = True Then GoTo BEFORE_EXIT
   
   If flagUpdate_Date = False Then
      If Not UpdatePlanEquipMeter Then
         GoTo BEFORE_EXIT:
      End If
      flagUpdate_Date = True
   End If
   
   mYear = Right$(mskDate_Out_Repair.Text, 4)
   mMonth = mID$(mskDate_Out_Repair.Text, 4, 2)
   mDay = Left$(mskDate_Out_Repair.Text, 2)
   
   mYear = mYear & mMonth
   
   If Not GetRepairReqMeter(mYear, mDay, txtOut_Meter, txtOut_Total) Then
      GoTo BEFORE_EXIT:
   End If
   
   With mskDate_Out_Repair
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Out_Repair_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Report_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_Report)
   With mskDate_Report
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Report_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Work_Click()
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(0))
   With mskDate(0)
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Work_Click")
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

   Call SetModeByCmdDel

BEFORE_EXIT:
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

Private Sub SetModeByCmdDel()
On Error GoTo ErrHandle
Dim iRow As Long

   '************** Mode add **********
   If RepairMode = Add Then
      cmdEdit_Eq.Caption = "แก้ไขรายการ"
      cmdDel_Eq.Caption = "ลบรายการ"
      cmdSave.Enabled = True
      cmdCancel.Enabled = True
      Call ClearDataRepair_Detail
      Call SetRepairMode
      Call FillData
      RepairMode = Initial
      mLock.UnlockUI
      If txtRepair_Desc.Enabled Then txtRepair_Desc.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   '************** Mode Delete **********
   If grdRepair.row > 0 Then
      If mCArray1.ItemCount > 0 Then
         iRow = grdRepair.row
         If MsgBox(GetMsg(Delete_Data_Confirm, "รายการที่ตรวจสอบ/ซ่อม"), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
            mCArray1.Remove grdRepair.RowIndex(grdRepair.row)
            Call ListOrderSeq
            mCGridEx1.Rebind
            If grdRepair.ItemCount > 0 Then
               grdRepair.row = iRow
            End If
            Call SetRepairMode
            Call FillData
      End If
   End If
   
BEFORE_EXIT:
   grdRepair.Enabled = True
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeByCmdDel")
   err.Raise gErrhandler.LastErrNo, "SetModeByCmdDel", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   If mCArray1.ItemCount > 0 Then
        EQ_SYSTEM_ID = Trim$(mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_ID))
        txtRepair_Desc.Text = mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_DESC)
        txtEq_System_Code.Text = mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_CODE)
        txtEq_System_Name.Text = mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_NAME)
        txtEstimate_Expense.Text = mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_ESTIMATE_EXPENSE)
      
        If MainMode = Add Or MainMode = Edit Then
            If Len(Trim$(mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_ID))) <> 0 Then
                cmdAdd_Eq.Enabled = True
                cmdDel_Eq.Enabled = True
                cmdEdit_Eq.Enabled = True
            End If
        End If
   Else
        Call ClearDataRepair_Detail
        If MainMode <> Initial Then
            cmdAdd_Eq.Enabled = True
            cmdDel_Eq.Enabled = False
            cmdEdit_Eq.Enabled = False
        End If
          
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบรายงานขอซ่อม"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteRepair Then GoTo BEFORE_EXIT
   MainMode = Initial
   Call SetMainMode(MainMode)
   Call mCArray1.Clear
   Call mCGridEx1.DataClear
   Call mCGridEx1.Rebind
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtDoc_Id.Text = ""
   mLock.UnlockUI
   If txtDoc_Id.Enabled Then txtDoc_Id.SetFocus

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

Private Sub cmdEdit_Eq_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   '************** Mode add **********
   If RepairMode = Add Then
      If Not Validate_RepairDetail(True) Then GoTo BEFORE_EXIT
      Call Add_Data_To_GridRepair(True)
      cmdEq_Sysytem_Code.Enabled = True
      Call ClearDataRepair_Detail
      mLock.UnlockUI
      If txtRepair_Desc.Enabled Then txtRepair_Desc.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '************** Mode Edit **********
   If Not Validate_RepairDetail(False) Then GoTo BEFORE_EXIT
   Call Add_Data_To_GridRepair(False)
   txtEstimate_Expense.Text = Format_Number(txtEstimate_Expense.Text, 2, True)
   cmdEq_Sysytem_Code.Enabled = False

BEFORE_EXIT:
   grdRepair.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   grdRepair.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Eq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_RepairDetail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim i As Long
Dim target As Long

   Validate_RepairDetail = False
   target = grdRepair.row
   
   If Not Validate_Repair_Eq Then
      GoTo BEFORE_EXIT
   End If
   
   If blncmdAdd Then
      For i = 0 To mCArray1.ItemCount
         If mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_CODE) = Trim$(txtEq_System_Code.Text) And _
            mCArray1.data(i, CONST_REPAIR_DESC) = Trim$(txtRepair_Desc.Text) Then
            MsgBox GetMsg(Duplicate_Data, "รายการที่ตรวจสอบ/ซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtRepair_Desc.Enabled Then
               txtRepair_Desc.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Next i
   Else
      For i = 0 To mCArray1.ItemCount
         If i <> target Then
            If mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_CODE) = Trim$(txtEq_System_Code.Text) And _
               mCArray1.data(i, CONST_REPAIR_DESC) = Trim$(txtRepair_Desc.Text) Then
               MsgBox GetMsg(Duplicate_Data, "รายการที่ตรวจสอบ/ซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtRepair_Desc.Enabled Then
                  txtRepair_Desc.SetFocus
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

Private Function Validate_Repair_Eq() As Boolean
On Error GoTo ErrHandle

   Validate_Repair_Eq = False
   
   If Len(txtRepair_Desc.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รายการที่ตรวจสอบ/ซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtRepair_Desc.Enabled Then
         txtRepair_Desc.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Len(txtEq_System_Code.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสระบบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEq_System_Code.Enabled Then
         txtEq_System_Code.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtEq_System_Name.Text) = 0 Then
      If Not GetEq_System(txtEq_System_Code.Text) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Len(Trim$(txtEstimate_Expense.Text)) > 0 Then
      If Not CheckNumberFloating(txtEstimate_Expense.Text, "99999999999999.99") Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ประมาณราคาค่าซ่อม", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEstimate_Expense.Enabled Then
            txtEstimate_Expense.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      MsgBox GetMsg(Missing_Data, "ประมาณราคาค่าซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtEstimate_Expense.Enabled Then
         txtEstimate_Expense.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_Repair_Eq = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Repair_Eq")
   err.Raise gErrhandler.LastErrNo, "Validate_Repair_Eq", gErrhandler.LastErrMsg
End Function

Private Sub cmdEq_Sysytem_Code_Click()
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
      GoTo BEFORE_EXIT
   End If
   EQ_SYSTEM_ID = strID
   txtEq_System_Code.Text = strCode
   txtEq_System_Name.Text = strName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Sub

Private Sub cmdF126_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS479
   
   Set frm = New frmEMSS479
   frm.show vbModal
   
   If Not frm.SelectOK Then
      GoTo BEFORE_EXIT
   End If
   
   mTransID = frm.TransID
   mPartID = frm.PartID
   mTransOrderN = frm.TransOrderN
   
   MskMachineID.Text = frm.DohNo
   DOH_ID_NEW = frm.DohID
   txtF126No.Text = frm.F126No
   
   Call MskMachineID_KeyDown(13, 0)
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdF126_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFactory_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim tmpColl As Collection
   If LstRepairReqPartStock(REPAIR_REQ_ID, tmpColl) Then
        Set frmEMSS421p.DataCollection = tmpColl
        frmEMSS421p.sRepairReqID = REPAIR_REQ_ID
        frmEMSS421p.FormEdit = blnIsEditMode
        frmEMSS421p.show vbModal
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

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle
Dim selFormatMask As String

   frmEMSS_301.budgetEquipType = gCurrBudgetEquipType
   frmEMSS_301.OwnerOrg = True
   frmEMSS_301.UnLockOrg = True
   frmEMSS_301.show vbModal
   If frmEMSS_301.gConfirm Then
      DOH_ID_OLD = DOH_ID_NEW
      DOH_NO_OLD = DOH_NO_NEW
      DOH_ID_NEW = frmEMSS_301.gDOH_ID
      DOH_NO_NEW = frmEMSS_301.gDOH_NO
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         selFormatMask = gConstMachineMask9
      Else ' นอกเงินทุน
         selFormatMask = gConstMachineMask8
      End If
      'MskMachineID.Text = FormatMask(frmEMSS_301.gDOH_NO, selFormatMask)
      MskMachineID.Text = frmEMSS_301.gDOH_NO
      txtMachineBrand.Text = frmEMSS_301.gEQ_MAKE_NAME
      txtMachineRelease.Text = frmEMSS_301.gEQ_MODEL_NAME
      chkChange_Engine.Enabled = True
      If Not GetRepairReqEquip Then
         DOH_ID_NEW = ""
         DOH_NO_NEW = ""
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
            MskMachineID.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            MskMachineID.Text = gConstMachineFormat8
         End If
         txtMachineBrand.Text = ""
         txtMachineRelease.Text = ""
         Unload frmEMSS_301
         GoTo BEFORE_EXIT:
      End If
   Else
      If InStr(MskMachineID.Text, "_") > 0 Then
         DOH_ID_NEW = ""
         DOH_NO_NEW = ""
         chkChange_Engine.Enabled = False
      End If
   End If
   Unload frmEMSS_301

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub cmdMachineNo_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS_301
   
   Set frm = New frmEMSS_301
   frm.OwnerOrg = True
   frm.UnLockOrg = True
   frm.budgetEquipType = gCurrBudgetType
   frm.show vbModal
   
   If Not frm.gConfirm Then
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         mskMachineNoOld.Text = gConstMachineFormat9
      Else ' นอกเงินทุน
         mskMachineNoOld.Text = gConstMachineFormat8
      End If
      GoTo BEFORE_EXIT
   End If
   
   mskMachineNoOld.Text = frm.gDOH_NO
   mEngineDOH_ID_Old = frm.gDOH_ID
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Id_Operate_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim strOrgCode As String
   Dim frm As frmEMSS815
   Set frm = New frmEMSS815

   frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   frm.gService_Type = gUser.Org_Level
   frm.gSCREEN_ID = "frmEMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.show vbModal
   If Not frm.SelectCancel Then
      ORG_ID_OPERATE = frm.gOrg_ID
'      mOrgCode = FRM.gORG_CODE
'      mOrgSubCode = FRM.gORG_SUBCODE
      mskOrgCode.Text = frm.gOrg_Code & "-" & frm.gORG_SUBCODE
'      txtOrgCode.Text = FRM.gORG_CODE & "-" & FRM.gORG_SUBCODE
   End If
   Unload frm

   mLock.UnlockUI
   If mskOrgCode.Enabled Then mskOrgCode.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Id_Operate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdP601_Click()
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
   
   frmEMSS421s.Doc_Status = ""
   frmEMSS421s.show vbModal
   If frmEMSS421s.gConfirm Then
      REPAIR_REQ_ID = frmEMSS421s.REPAIR_REQ_ID
      DOC_NO = frmEMSS421s.DOC_NO
      txtDoc_Id.Text = frmEMSS421s.DOC_NO
      If Not GetMainData(CONST_SERVICE_OPTION_SEARCH) Then GoTo BEFORE_EXIT
         MainMode = Ready
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         Call SetRepairMode
         Call FillData
         Call SumPrice
         
         SmartTab1.Selected(0) = True
   End If
   Unload frmEMSS421s

BEFORE_EXIT:
   Set frmEMSS421s = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOC")
   err.Raise gErrhandler.LastErrNo, "SelectDOC", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF401
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   
   Call clsReport.AddParam(mGetRepairReqOption, "SERVICE_OPTION")
   Call clsReport.AddParam(Trim$(txtDoc_Id.Text), "DOC_NO")
   Call clsReport.AddParam(REPAIR_REQ_ID, "REPAIR_REQ_ID")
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

Private Sub cmdPart_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS831
   Dim clsPart As clsPart
   
   Set frm = New frmEMSS831
   
   frm.gPartTypeCode = "09"
   frm.show vbModal, Me
   
   If frm.gConfirm Then
      Set clsPart = frm.gClsPart
      txtPartCode.Text = clsPart.PartCode
      txtPartName.Text = clsPart.PartName
      mCompPartID = clsPart.PartID
      txtUnitName.Text = clsPart.UnitName
   End If
   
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSysCode_Click()
   frmEMSS411s.show
End Sub

Private Sub Command4_Click()
   frmEMSS_301.show vbModal
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   'fraTab.Refresh
   'SmartTab1.DrawImage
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   MainMode = Add
   Call SetMainMode(MainMode)
   Call SetMode(Me, Add)
   Call SetRepairMode
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   
   Call GetLastRepReqSign
   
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

   mPassData = False
   If MainMode = Edit Then
      txtDoc_Id.Text = DOC_NO
      If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
         MainMode = Ready
         Call FillData
         Call SumPrice
      Else
         MainMode = Initial
      End If
   Else
      MainMode = Initial
      txtDoc_Id.Text = ""
   End If
   
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   
   If RepairMode = Add Then
      cmdEdit_Eq.Caption = "แก้ไขรายการ"
      cmdDel_Eq.Caption = "ลบรายการ"
   End If
   RepairMode = Initial

   Call SetRepairMode
      
   cmdEq_Sysytem_Code.Enabled = False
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
   
   If SmartTab1.Selected(1) = True Then
      If chkApprove.value = 0 Then
         MsgBox "ไม่สามารถปรับปรุงส่วนนี้ได้ เนื่องจากยังไม่มีการอนุมัติ", vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   MainMode = Edit
   Call SetMainMode(MainMode)
   Call SetMode(Me, Edit)
   Call SetRepairMode
   DOH_ID_OLD = DOH_ID_NEW
   DOH_NO_OLD = DOH_NO_NEW
   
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

   If mWarning Then
      frmEMSS400.pFromMenu = bFromMenu
      Call Openform_Child(frmEMSS400)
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim error As String
   
   If SmartTab1.Selected(0) Then
      mPassData = False
      If SaveAllData Then
         If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
            MainMode = Ready
            Call FillData
            Call SetMode(Me, MainMode)
            Call SetMainMode(MainMode)
            cmdEq_Sysytem_Code.Enabled = False
         End If
         If RepairMode = Add Then
            cmdEdit_Eq.Caption = "แก้ไขรายการ"
            cmdDel_Eq.Caption = "ลบรายการ"
         End If
         RepairMode = Initial
      
         Call SetRepairMode
   
      End If
   ElseIf SmartTab1.Selected(1) Then
      If Not Validate_Repair2 Then
         GoTo BEFORE_EXIT:
      End If
      
      If Not CheckStatus Then
         GoTo BEFORE_EXIT:
      End If
      
      mCheckEC1 = "Y"
      If Not UpdateRepairReq2(error) Then
         GoTo BEFORE_EXIT
      End If
      If mCheckEC1 = "N" Then
         If Not UpdateRepairReq2(error) Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      
      If Not GetMainData(CONST_SERVICE_OPTION_ENTER) Then
         GoTo BEFORE_EXIT
      End If
      
      Call FillData
      Call SetEdit2(True)
      Call SumPrice
      
      MainMode = Ready
      Call SetMode(Me, MainMode)
      Call SetMainMode(MainMode)
      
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdP601.tag = "SEARCH"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"

   Call InitForm_Style(Me)

    fra2.Top = fra1.Top
    fra2.Left = fra1.Left
    
    fra1.BackColor = COLOR_TAB_PANEL
    Frame3.BackColor = COLOR_TAB_PANEL
    Frame1.BackColor = COLOR_TAB_PANEL
    Frame8.BackColor = COLOR_TAB_PANEL
    Frame5.BackColor = COLOR_TAB_PANEL
    fra2.BackColor = COLOR_TAB_PANEL
    Frame1.BackColor = COLOR_TAB_PANEL
    Frame4.BackColor = COLOR_TAB_PANEL
    Frame2.BackColor = COLOR_TAB_PANEL
    Frame6.BackColor = COLOR_TAB_PANEL
    Frame7.BackColor = COLOR_TAB_PANEL
    Frame10.BackColor = COLOR_TAB_PANEL
    Frame11.BackColor = COLOR_TAB_PANEL
    Frame9.BackColor = COLOR_TAB_PANEL
    fraCloseJob.BackColor = COLOR_TAB_PANEL
    fraCancelJob.BackColor = COLOR_TAB_PANEL
    
   SmartTab1.AddMenu ("รายการตรวจซ่อม")
   SmartTab1.AddMenu ("เฉพาะโรงงาน")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachineID.Mask = gConstMachineMask9
      MskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      MskMachineID.Mask = gConstMachineMask8
      MskMachineID.Text = gConstMachineFormat8
   End If
   mskOrgCode.Mask = gConstOrgAddressMask
   
   '*********InitGrid********
   Call InitGridRepair
   Call InitGridP405
   Call InitGridP104
   Call InitGridEXP
   Call InitGridEA2
   
   '*********Set Button*******
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetMainMode(MainMode)
   Call SetRepairMode
   
   '*********cboRepairType****
   Call LoadDataRepairType
   
   cmdDate_close_Y.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_Approve.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_close.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_In_Repair.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_Out_Repair.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_Report.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_Work.Picture = LoadResPicture("CALENDAR", 0)
   cmdEq_Sysytem_Code.Enabled = False
   flagUpdate_Date = False
   If mPassData = True Then
      Call SetNewReport
   End If
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtIn_Total.Enabled = False
   txtOut_Total.Enabled = False
   
   cboDriverName.Clone = gCboOfficer
   cboDriverName.LockLevel = cbsOffice
   
   cboReportName.Clone = gCboOfficer
   cboReportName.LockLevel = cbsOffice
   
   cboApproveName.Clone = gCboOfficer
   cboApproveName.LockLevel = cbsOffice
   
   cboInCheckName.Clone = gCboOfficer
   cboInCheckName.LockLevel = cbsOffice
   
   cboInBossName.Clone = gCboOfficer
   cboInBossName.LockLevel = cbsOffice
   
   cboOutCheckName.Clone = gCboOfficer
   cboOutCheckName.LockLevel = cbsOffice
   
   cboOutBossName.Clone = gCboOfficer
   cboOutBossName.LockLevel = cbsOffice
   
   cboCloseName.Clone = gCboOfficer
   cboCloseName.LockLevel = cbsOffice
   
   cboClose_Y.Clone = gCboOfficer
   cboClose_Y.LockLevel = cbsOffice
   
      If mWarning = True Then
         If Not GetMainData(CONST_SERVICE_OPTION_SEARCH) Then GoTo BEFORE_EXIT
         
         MainMode = Ready
         Call SetMode(Me, MainMode)
         Call SetMainMode(MainMode)
         Call SetRepairMode
         Call FillData
         Call SumPrice
         
         SmartTab1.Selected(0) = True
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

Private Sub Option1_Click()
      fraCloseJob.Visible = True
      fraCancelJob.Visible = False
End Sub

Private Sub Option2_Click()
      fraCloseJob.Visible = False
      fraCancelJob.Visible = True
End Sub

Private Sub chkDoc_Status_Click()
On Error GoTo ErrHandle

   If chkDoc_Status.value = 1 Then
      optObstacle_Y.Visible = True
      optObstacle_N.Visible = True
      
      optObstacle_Y.value = True
      fraCloseJob.Visible = True
      fraCancelJob.Visible = False
      
      mskDate_Out_Repair.Enabled = True
      cmdDate_Out_Repair.Enabled = True
      txtOut_Meter.Enabled = True
      txtOut_Total.Enabled = True
      
      lblDate23.Visible = True
      mskDate_Close_y.Visible = True
      cmdDate_close_Y.Visible = True
      
      fraCloseJob.ForeColor = CONST_TEXT_BLUE
      
      Label30.ForeColor = CONST_TEXT_BLUE
      lblDate23.ForeColor = CONST_TEXT_BLUE

      Call SetColor(True)
   Else
      optObstacle_Y.Visible = False
      optObstacle_N.Visible = False
      
      mskDate_Close.Text = gConstMskDate
      mskDate_Close_y.Text = gConstMskDate
      
      fraCloseJob.Visible = True
      fraCancelJob.Visible = False
      
      mskDate_Out_Repair.Enabled = False
      cmdDate_Out_Repair.Enabled = False
      txtOut_Meter.Enabled = False
      txtOut_Total.Enabled = False
      
      lblDate23.Visible = False
      mskDate_Close_y.Visible = False
      cmdDate_close_Y.Visible = False
      
      fraCloseJob.ForeColor = CONST_TEXT_BLACK
      Label30.ForeColor = CONST_TEXT_BLACK
      lblDate23.ForeColor = CONST_TEXT_BLACK

      Call SetColor(False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkDoc_Status_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call SmartTab1.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSS421 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub grdRepair_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call FillDataRepair

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdRepair_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDataRepair()
On Error GoTo ErrHandle

   If grdRepair.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   EQ_SYSTEM_ID = Trim$(mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_ID))
   txtRepair_Desc.Text = mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_DESC)
   txtEq_System_Code.Text = mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_CODE)
   txtEq_System_Name.Text = mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_NAME)
   txtEstimate_Expense.Text = mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_ESTIMATE_EXPENSE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDataRepair")
   err.Raise gErrhandler.LastErrNo, "FillDataRepair", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_approve_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_Approve)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Approve_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle

   If Not Validate_Date(mskDate(0).Text, True, , "วันที่ พ.6-01", False) Then
      txtPeriod.Text = ""
      txtBudgetYear.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtPeriod.Text = GetPeriod(mskDate(0).Text)
   txtBudgetYear.Text = GetBudgetYear(Trim$(mskDate(0).Text))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Close_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_Close)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Close_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_close_Y_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_Close_y)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Close_y_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskdate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_In_Repair_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim mYear As String
   Dim mDay As String
   Dim mMonth As String

   If Not Validate_Date(mskDate_In_Repair.Text, True, , , False, False) Then
      txtIn_Meter.Text = ""
      txtIn_Total.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If optRepairType(2).value = True Then GoTo BEFORE_EXIT
   
   If flagUpdate_Date = False Then
      If Not UpdatePlanEquipMeter Then
         GoTo BEFORE_EXIT:
      End If
      flagUpdate_Date = True
   End If
   
   mYear = Right$(mskDate_In_Repair.Text, 4)
   mMonth = mID$(mskDate_In_Repair.Text, 4, 2)
   mDay = Left$(mskDate_In_Repair.Text, 2)
   
   mYear = mYear & mMonth
   
   If Not GetRepairReqMeter(mYear, mDay, txtIn_Meter, txtIn_Total) Then
      GoTo BEFORE_EXIT:
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_In_Repair_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_In_Repair_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_In_Repair)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_In_Repair_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_LostFocus(index As Integer)
On Error GoTo ErrHandle

   If mskDate(0).Text = gConstMskDate Then
      GoTo BEFORE_EXIT:
   Else

   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Out_Repair_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim mYear As String
   Dim mDay As String
   Dim mMonth As String

   If Not Validate_Date(mskDate_Out_Repair.Text, True, , , False, False) Then
      txtOut_Meter.Text = ""
      txtOut_Total.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If optRepairType(2).value = True Then GoTo BEFORE_EXIT
   
   If flagUpdate_Date = False Then
      If Not UpdatePlanEquipMeter Then
         GoTo BEFORE_EXIT:
      End If
      flagUpdate_Date = True
   End If
   
   mYear = Right$(mskDate_Out_Repair.Text, 4)
   mMonth = mID$(mskDate_Out_Repair.Text, 4, 2)
   mDay = Left$(mskDate_Out_Repair.Text, 2)
   
   mYear = mYear & mMonth
   
   If Not GetRepairReqMeter(mYear, mDay, txtOut_Meter, txtOut_Total) Then
      GoTo BEFORE_EXIT:
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Out_Repair_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Out_Repair_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskDate_Out_Repair)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Out_Repair_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Report_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskDate_Report)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Report_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MainMode = Initial Then
      GoTo BEFORE_EXIT:
   End If
   txtMachineBrand.Text = ""
   txtMachineRelease.Text = ""
   chkChange_Engine.value = 0
   txtEngIDFr.Text = ""
   txtEngIDTo.Text = ""
   lblEngIDFr.Visible = False
   txtEngIDFr.Visible = False
   lblEngIDTo.Visible = False
   txtEngIDTo.Visible = False
   lblEngOld.Visible = False
   mskMachineNoOld.Visible = False
   cmdMachineNo.Visible = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskMachineID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(MskMachineID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachineID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNoOld_Change()
On Error GoTo ErrHandle
   
   mEngineDOH_ID_Old = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNoOld_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNoOld_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Machine(mskMachineNoOld.Text, True, "เดิมเป็นของ") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetRepairReqEquip("OLD") Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNoOld_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Gotfocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachineID_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      DOH_NO_NEW = MskMachineID.Text
      If Not GetRepairReqEquip Then
         DOH_ID_NEW = ""
         DOH_NO_NEW = ""
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
            MskMachineID.Text = gConstMachineFormat9
         Else ' นอกเงินทุน
            MskMachineID.Text = gConstMachineFormat8
         End If
         txtMachineBrand.Text = ""
         txtMachineRelease.Text = ""
         chkChange_Engine.Enabled = False
         GoTo BEFORE_EXIT:
      End If
      chkChange_Engine.Enabled = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskMachineID_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim temp_code As String
Dim temp_sub As String

   If KeyCode = vbKeyReturn Then
      If Trim$(mskOrgCode.Text) = gConstOrgAddressFormat Then
         MsgBox GetMsg(Missing_Data, "เครื่องจักรกลอยู่ที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      temp_code = Left$(mskOrgCode.Text, 3)
      temp_sub = Right$(mskOrgCode.Text, 2)
      If Len(Trim$(Replace$(temp_sub, "_", ""))) = 0 Then
         temp_sub = "00"
      End If
      If Not GetOrgID(temp_code, temp_sub) Then
         GoTo BEFORE_EXIT
      End If
      mskOrgCode.Text = temp_code & "-" & temp_sub
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optObstacle_N_Click()
On Error GoTo ErrHandle

   fraCancelJob.Visible = True
   fraCloseJob.Visible = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optParts_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optObstacle_Y_Click()
On Error GoTo ErrHandle

   fraCloseJob.Visible = True
   fraCancelJob.Visible = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optParts_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRepairType_Click(index As Integer)
On Error GoTo ErrHandle

   Select Case index
      Case 0   'ซ่อมทั่วไป
         chkComponent.Visible = True
         chkComponent.value = 0
         chkOpenReq.Visible = False
         chkOpenReq.value = 0
         fraSwap1.Visible = False
         fraSwap2.Visible = False
         fraSwap3.Visible = False
         
         txtPartCode.Enabled = False
         cmdPart.Enabled = False
         txtPartName.Enabled = False
         txtQuantity.Enabled = False
         
      Case 1   'ซ่อมปรับปรุงสภาพ
         chkComponent.Visible = True
         chkComponent.value = 0
         chkOpenReq.Visible = True
         chkOpenReq.value = 0
         fraSwap1.Visible = False
         fraSwap2.Visible = False
         fraSwap3.Visible = False
         
         txtPartCode.Enabled = False
         cmdPart.Enabled = False
         txtPartName.Enabled = False
         txtQuantity.Enabled = False
         
      Case 2   'ซ่อม Component
         chkComponent.Visible = False
         chkComponent.value = 0
         chkOpenReq.Visible = False
         chkOpenReq.value = 0
         fraSwap1.Visible = False
         fraSwap2.Visible = True
         fraSwap3.Visible = True
         
         txtPartCode.Enabled = True
         cmdPart.Enabled = True
         txtPartName.Enabled = False
         txtQuantity.Enabled = True
         
   End Select
   
   txtF126No.Text = ""
   mTransID = ""
   mPartID = ""
   mTransOrderN = ""
   mCompPartID = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtQuantity.Text = ""
   txtUnitName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRepairType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle

   Dim i As Integer

   If index = 0 Then
       fra1.Visible = True
       fra2.Visible = False
   ElseIf index = 1 Then
      fra1.Visible = False
      fra2.Visible = True
      
      'If optRepairType(1).value = True Then
      '   cboRepair_Type.listindex = 7
      'ElseIf optRepairType(2).value = True Then
      '   cboRepair_Type.listindex = 2
      'End If
      
      If optRepairType(1).value = True Then
         For i = 0 To cboRepair_Type.ListCount - 1
            If cboRepair_Type.ItemData(i) = mRepairTypeOverhaulID Then
               cboRepair_Type.listindex = i
               Exit For
            End If
         Next i
      ElseIf optRepairType(2).value = True Then
         For i = 0 To cboRepair_Type.ListCount - 1
            If cboRepair_Type.ItemData(i) = mRepairTypeComponentID Then
               cboRepair_Type.listindex = i
               Exit For
            End If
         Next i
      End If
   End If
   
   Call SetMainMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SetRepairMode() As Boolean
On Error GoTo ErrHandle
Dim bdata As Boolean

   If MainMode = Initial Or MainMode = Ready Then
      bdata = False
      cmdAdd_Eq.Enabled = False
      cmdEdit_Eq.Enabled = False
      cmdDel_Eq.Enabled = False
      Call SetTextRepair(bdata)
   Else
      cmdAdd_Eq.Enabled = True
      If grdRepair.ItemCount > 0 Then
         grdRepair.Enabled = True
         grdRepair.TabStop = True
         bdata = True
         cmdEdit_Eq.Enabled = True
         cmdDel_Eq.Enabled = True
         Call SetTextRepair(bdata)
         cmdEq_Sysytem_Code.Enabled = True
      Else
         grdRepair.Enabled = False
         grdRepair.TabStop = False
         bdata = False
         cmdEdit_Eq.Enabled = False
         cmdDel_Eq.Enabled = False
         Call SetTextRepair(bdata)
         cmdEq_Sysytem_Code.Enabled = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetRepairMode")
   err.Raise gErrhandler.LastErrNo, "SetRepairMode", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit2_Click()
On Error GoTo ErrHandle

   Call SetEdit2(False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
      cmdExit.Enabled = True
      cmdExit.Visible = True
'      cmdSave2.Visible = False
'      cmdCancel2.Visible = False
      cmdDate_In_Repair.Enabled = False
      cmdDate_Out_Repair.Enabled = False
      cmdDate_close.Enabled = False
      cmdDate_close_Y.Enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = True
            UI.TabStop = False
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
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = False
            UI.TabStop = False
         End If
      Next
      txtDoc_Id.Locked = False
      cmdP601.Enabled = cBoolTag(cmdP601.tag)
   Else
      fraTab.Enabled = False
'      cmdEdit2.Enabled = False
      cmdExit.Enabled = False
      cmdExit.Visible = False
'      cmdSave2.Enabled = True
'      cmdSave2.Visible = True
'      cmdCancel2.Enabled = True
'      cmdCancel2.Visible = True
      cmdDate_In_Repair.Enabled = True
      cmdDate_Out_Repair.Enabled = True
      cmdDate_close.Enabled = True
      cmdDate_close_Y.Enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = False
            UI.TabStop = True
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
            UI.TabStop = False
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = True
            UI.TabStop = False
         End If
      Next
      MskMachineID.Enabled = False
      cmdMachineID.Enabled = False
      mskOrgCode.Enabled = False
      cmdOrg_Id_Operate.Enabled = False
      txtPresent_Name.Enabled = False
      mskDate(0).Enabled = False
      cmdDate_Work.Enabled = False
      txtDoc_Id.Locked = True
      cmdP601.Enabled = False
      chkChange_Engine.Enabled = False
      txtEngIDTo.Locked = True
      mskDate_In_Repair.Enabled = False
      mskDate_Out_Repair.Enabled = False
   End If
   txtIn_Total.Enabled = False
   txtOut_Total.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEdit2")
   err.Raise gErrhandler.LastErrNo, "SetEdit2", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not Validate_Repair2 Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not CheckStatus Then
      GoTo BEFORE_EXIT:
   End If
   
   If UpdateRepairReq2 Then
      If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
         Call FillData
         Call SetEdit2(True)
      Else
         Call SetEdit2(False)
      End If
   Else
      Call SetEdit2(False)
   End If
   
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

Private Function UpdateRepairReq2(Optional ByRef error As String = "") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim lngSout As Long
Dim Flag_approve As String
Dim Flag_obstacle As String
Dim Flag_collect_owner As String
Dim Flag_doc_status As String
Dim Doc_Status As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sEstimate As String
Dim i As Long
Dim RowCount As Long
Dim temp As String

Dim lngRetCode As Long
Dim strRetMsg As String

   UpdateRepairReq2 = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_ID", REPAIR_REQ_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", DOH_ID_NEW) Then
      GoTo BEFORE_EXIT:
   End If
   
   temp = ""
   If optRepairType(0).value Then
      temp = CONST_REPAIR_REQ_TYPE_REPAIR
   ElseIf optRepairType(1).value Then
      temp = CONST_REPAIR_REQ_TYPE_OVERHAUL
   ElseIf optRepairType(2).value Then
      temp = CONST_REPAIR_REQ_TYPE_COMPONENT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_TYPE", temp) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_USABLE", IIf(chkUsable.value, "Y", "N")) Then
      GoTo BEFORE_EXIT:
   End If
   
   If chkApprove.value = 1 Then
      Flag_approve = "Y"
   Else
      Flag_approve = "N"
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mskDate_In_Repair.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "IN_REPAIR_DATE", DateDMY2YMD(Trim$(mskDate_In_Repair.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "IN_REPAIR_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, pSASD, "IN_METER_D", Trim$(txtIn_Meter.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "IN_METER_T", Trim$(txtIn_Total.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "IN_CHECK_NAME", Trim$(cboInCheckName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "IN_CHECK_POSITION", Trim$(txtInCheckPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "IN_BOSS_NAME", Trim$(cboInBossName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "IN_BOSS_POSITION", Trim$(txtInBossPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If mskDate_Out_Repair.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "OUT_REPAIR_DATE", DateDMY2YMD(Trim$(mskDate_Out_Repair.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "OUT_REPAIR_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, pSASD, "OUT_METER_D", Trim$(txtOut_Meter.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "OUT_METER_T", Trim$(txtOut_Total.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "OUT_CHECK_NAME", Trim$(cboOutCheckName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "OUT_CHECK_POSITION", Trim$(txtOutCheckPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "OUT_BOSS_NAME", Trim$(cboOutBossName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "OUT_BOSS_POSITION", Trim$(txtOutBossPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   temp = cboRepair_Type.Text
   i = InStr(1, temp, " ")
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_TYPE_ID", cboRepair_Type.ItemData(ListIndexID(cboRepair_Type))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_TYPE_CODE", Left$(temp, i - 1)) Then
      GoTo BEFORE_EXIT:
   End If

   If chkCollect_Owner.value = 1 Then
      Flag_collect_owner = "Y"
   Else
      Flag_collect_owner = "N"
   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_COLLECT_OWNER", Flag_collect_owner) Then
      GoTo BEFORE_EXIT:
   End If
   
   
   If chkDoc_Status.value = 1 Then    '*******ปิดงาน
      If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", gReqStatus.Close) Then
         GoTo BEFORE_EXIT:
      End If
      
      If optObstacle_Y.value = True Then     '****** ให้บริการ
         If Not SASDAddVar(gSASc, pSASD, "FLAG_OBSTACLE", "N") Then
            GoTo BEFORE_EXIT:
         End If
         
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboClose_Y.Text)) Then
            GoTo BEFORE_EXIT:
         End If
      
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_POSITION", Trim$(txtPosition_Y.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         
         If mskDate_Close_y.Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", DateDMY2YMD(Trim$(mskDate_Close_y.Text))) Then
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
         
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboCloseName.Text)) Then
            GoTo BEFORE_EXIT:
         End If
      
         If Not SASDAddVar(gSASc, pSASD, "CLOSE_POSITION", Trim$(txtClosePosition.Text)) Then
            GoTo BEFORE_EXIT:
         End If
         
         If mskDate_Close.Text <> gConstMskDate Then
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", DateDMY2YMD(Trim$(mskDate_Close.Text))) Then
               GoTo BEFORE_EXIT:
            End If
         Else
            If Not SASDAddVar(gSASc, pSASD, "CLOSE_DATE", "") Then
               GoTo BEFORE_EXIT:
            End If
         End If
      End If
   Else     '********ยังไม่ปิดงาน
      If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", gReqStatus.Approve) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "FLAG_OBSTACLE", "N") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "OBSTACLE", Trim$(txtObstacle.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "CLOSE_NAME", Trim$(cboClose_Y.Text)) Then
         GoTo BEFORE_EXIT:
      End If
   
      If Not SASDAddVar(gSASc, pSASD, "CLOSE_POSITION", Trim$(txtPosition_Y.Text)) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "CHECK_EC1", mCheckEC1) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, "E4_UpdRepairReq2", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   error = SASDGetValue(gSASc, lngSout, "ERROR")
   If error = "EC1" Then
      If Not SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg, , True, True) Then
         GoTo BEFORE_EXIT
      End If
      mCheckEC1 = "N"
   Else
      If Not SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg) Then
         GoTo BEFORE_EXIT
      End If
      
      If lngRetCode <> RET_OK Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   UpdateRepairReq2 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRepairReq2")
   err.Raise gErrhandler.LastErrNo, "UpdateRepairReq2", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel2_Click()
On Error GoTo ErrHandle

   Call ClearAllData
   Call SetMainMode(Ready)
   If GetMainData(CONST_SERVICE_OPTION_ENTER) Then
      MainMode = Ready
      Call FillData
      Call SetEdit2(True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub txtClosePosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtClosePosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtClosePosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_Id_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim temp As String
   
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_Id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_Id_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDoc_Id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_Id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_ID_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim Errcode As Long

   If KeyCode = vbKeyReturn Then
   
      If Not CheckKeyDown_Permission(cmdP601.tag, KeyCode) Then
         GoTo BEFORE_EXIT
      End If
   
      If MainMode = Initial Or MainMode = Ready Then
         If Trim$(txtDoc_Id.Text) = "" Then
            'SendKeys "{TAB}"
         Else
            DOC_NO = Trim$(txtDoc_Id.Text)
            If Not GetMainData(CONST_SERVICE_OPTION_ENTER) Then GoTo BEFORE_EXIT
               MainMode = Ready
               Call SetMode(Me, MainMode)
               Call SetMainMode(MainMode)
               Call SetRepairMode
               Call FillData
               Call SumPrice
               
               SmartTab1.Selected(0) = True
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_ID_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGridRepair()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx1 = New CGridEX
   If mPassData = False Then
      Set mCArray1 = New CGrdArray
   End If
   
   Call Grid_Init_Default(grdRepair, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการที่ตรวจสอบ/ซ่อม", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่วนหรือระบบ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณราคาค่าซ่อม", 3, jgexAlignRight)

   m_TotalWidth = 18

   Call CrateGrid(grdRepair, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdRepair, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_REPAIR_COL_COUNT)
   Call mCGridEx1.InitObject(grdRepair, mCArray1, , False)

   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   grdRepair.ColumnAutoResize = True
   grdRepair.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridRepair")
   err.Raise gErrhandler.LastErrNo, "InitGridRepair", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridP405()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CGrdArray
   
   Call Grid_Init_Default(grdP405, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.4-05", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปิดงาน", 1, jgexAlignCenter)
   
   m_TotalWidth = 4

   Call CrateGrid(grdP405, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdP405, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_P405_COL_COUNT)
   Call mCGridEx2.InitObject(grdP405, mCArray2, , False)

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = False
   grdP405.ColumnAutoResize = True
   grdP405.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridP405")
   err.Raise gErrhandler.LastErrNo, "InitGridP405", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridP104()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx3 = New CGridEX
   Set mCArray3 = New CGrdArray
   
   Call Grid_Init_Default(grdP104, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-04", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปิดงาน", 1, jgexAlignCenter)
   
   m_TotalWidth = 4

   Call CrateGrid(grdP104, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdP104, m_GXColumns, m_TotalWidth)
   Call mCArray3.init(CONST_P104_COL_COUNT)
   Call mCGridEx3.InitObject(grdP104, mCArray3, , False)

   mCGridEx3.AutoSortColumn = False
   mCGridEx3.NotColumnResize = False
   grdP104.ColumnAutoResize = True
   grdP104.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridP104")
   err.Raise gErrhandler.LastErrNo, "InitGridP104", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridEXP()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx4 = New CGridEX
   Set mCArray4 = New CGrdArray
   
   Call Grid_Init_Default(grdEXP, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 1, jgexAlignRight)
   
   m_TotalWidth = 2

   Call CrateGrid(grdEXP, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdEXP, m_GXColumns, m_TotalWidth)
   Call mCArray4.init(CONST_EXP_COL_COUNT)
   Call mCGridEx4.InitObject(grdEXP, mCArray4, , False)

   mCGridEx4.AutoSortColumn = False
   mCGridEx4.NotColumnResize = False
   grdEXP.ColumnAutoResize = True
   grdEXP.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridEXP")
   err.Raise gErrhandler.LastErrNo, "InitGridEXP", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridEA2()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx5 = New CGridEX
   Set mCArray5 = New CGrdArray
   
   Call Grid_Init_Default(grdEA2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ EA2", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปิดงาน", 1, jgexAlignCenter)
   
   m_TotalWidth = 4

   Call CrateGrid(grdEA2, m_GXColumns, m_TotalWidth)
   Call mCArray5.init(CONST_EA2_COL_COUNT)
   Call mCGridEx5.InitObject(grdEA2, mCArray5, , False)

   mCGridEx5.AutoSortColumn = False
   mCGridEx5.NotColumnResize = False
   grdEA2.ColumnAutoResize = True
   grdEA2.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridEA2")
   err.Raise gErrhandler.LastErrNo, "InitGridEA2", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextRepair(bdata As Boolean)
On Error GoTo ErrHandle

   If bdata = False Then
      txtRepair_Desc.Locked = True
      txtEq_System_Code.Locked = True
      txtEstimate_Expense.Locked = True
   Else
      txtRepair_Desc.Locked = False
      txtEq_System_Code.Locked = False
      txtEq_System_Name.Locked = False
      txtEstimate_Expense.Locked = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextRepair")
   err.Raise gErrhandler.LastErrNo, "SetTextRepair", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDataRepair_Detail()
On Error GoTo ErrHandle

   txtRepair_Desc.Text = ""
   txtEq_System_Code.Text = ""
   txtEq_System_Name.Text = ""
   txtEstimate_Expense.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataRepair_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearDataRepair_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddDataRepair()
On Error GoTo ErrHandle

   cmdAdd_Eq.Enabled = False
   cmdEdit_Eq.Enabled = True
   cmdDel_Eq.Enabled = True
   'cmdEdit_Eq.Caption = "ตกลง"
   'cmdDel_Eq.Caption = "ยกเลิก"
   cmdEdit_Eq.Caption = "บันทึกรายการ"
   cmdDel_Eq.Caption = "ยกเลิกรายการ"
'   cmdSave.Enabled = False
'   cmdCancel.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddDataRepair")
   err.Raise gErrhandler.LastErrNo, "Case_AddDataRepair", gErrhandler.LastErrMsg
End Sub

Private Sub Add_Data_To_GridRepair(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_REPAIR_COL_COUNT) As String

   pData(CONST_REPAIR_EQ_SYSTEM_ID) = EQ_SYSTEM_ID
   pData(CONST_REPAIR_DESC) = Trim$(txtRepair_Desc.Text)
   pData(CONST_REPAIR_EQ_SYSTEM_CODE) = Trim$(txtEq_System_Code.Text)
   pData(CONST_REPAIR_EQ_SYSTEM_NAME) = Trim(txtEq_System_Name.Text)
   pData(CONST_REPAIR_ESTIMATE_EXPENSE) = Format_Number(txtEstimate_Expense.Text, 2, True)
   
   If blnAdd Then
      pData(CONST_REPAIR_NUMBER) = grdRepair.ItemCount + 1
      mCArray1.Add pData
      mCGridEx1.Rebind
      grdRepair.row = grdRepair.ItemCount
   Else
      iRow = grdRepair.row
      mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_DESC) = pData(CONST_REPAIR_DESC)
      mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_ID) = pData(CONST_REPAIR_EQ_SYSTEM_ID)
      mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_CODE) = pData(CONST_REPAIR_EQ_SYSTEM_CODE)
      mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_EQ_SYSTEM_NAME) = pData(CONST_REPAIR_EQ_SYSTEM_NAME)
      mCArray1.data(grdRepair.RowIndex(grdRepair.row), CONST_REPAIR_ESTIMATE_EXPENSE) = pData(CONST_REPAIR_ESTIMATE_EXPENSE)
      mCGridEx1.RefreshRowIndex (grdRepair.row)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_GridRepair")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_GridRepair", gErrhandler.LastErrMsg
End Sub

Private Sub txtEd2_No_In_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEd2_No_In)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEd2_No_In_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEd2_No_Out_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEd2_No_Out)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEd2_No_Out_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngIDTo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngIDTo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngIDTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_System_Code_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If MainMode = Initial Then
      GoTo BEFORE_EXIT:
   End If
   
   EQ_SYSTEM_ID = ""
   txtEq_System_Name.Text = ""
   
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

Private Sub txtEq_System_Code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEq_System_Code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_System_Code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_System_Code_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim code As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtEq_System_Code.Text)) = 0 Then
      GoTo BEFORE_EXIT:
   End If

   code = Trim$(txtEq_System_Code.Text)
   If Not GetEq_System(code) Then
      GoTo BEFORE_EXIT:
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtEq_System_Code.Enabled Then
      txtEq_System_Code.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", Trim$(txtEq_System_Code.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   EQ_SYSTEM_ID = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_ID")
   txtEq_System_Name.Text = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_NAME")
   
   GetEq_System = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEq_System")
   err.Raise gErrhandler.LastErrNo, "GetEq_System", gErrhandler.LastErrMsg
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
   
   mCArray5.Clear
   mCGridEx5.Rebind

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   mGetRepairReqOption = GetOption '22/4/2004
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", GetOption) Then GoTo BEFORE_EXIT
   
   Select Case GetOption
   Case CONST_SERVICE_OPTION_ENTER
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDoc_Id.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_SEARCH
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_ID", REPAIR_REQ_ID) Then GoTo BEFORE_EXIT
   End Select
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

  
   If Not CallService(gSASc, "E4_GetRepairReq", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   REPAIR_REQ_ID = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_ID")
   ORG_ID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   ORG_CODE_SCODE = gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE")
   ORG_NAME = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   txtDoc_Id.Text = gSASc.SASDGetValue(lngSout, "DOC_NO")
   mskDate(0).Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "DOC_DATE"))
   BUDGET_YEAR = gSASc.SASDGetValue(lngSout, "BUDGET_YEAR")
   txtBudgetYear.Text = gSASc.SASDGetValue(lngSout, "BUDGET_YEAR")
   txtPeriod.Text = gSASc.SASDGetValue(lngSout, "PERIOD")
   DOH_NO_NEW = gSASc.SASDGetValue(lngSout, "DOH_NO")
   DOH_NO_OLD = gSASc.SASDGetValue(lngSout, "DOH_NO")
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      selFormatMask = gConstMachineMask9
   Else ' นอกเงินทุน
      selFormatMask = gConstMachineMask8
   End If
   MskMachineID.Text = FormatMask(gSASc.SASDGetValue(lngSout, "DOH_NO"), selFormatMask)
   DOH_ID_NEW = gSASc.SASDGetValue(lngSout, "DOH_ID")
   DOH_ID_OLD = gSASc.SASDGetValue(lngSout, "DOH_ID")
   EQ_MAKE_CODE = gSASc.SASDGetValue(lngSout, "EQ_MAKE_CODE")
   txtMachineBrand.Text = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
   EQ_MODEL_CODE = gSASc.SASDGetValue(lngSout, "EQ_MODEL_CODE")
   txtMachineRelease.Text = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
   ORG_ID_OPERATE = gSASc.SASDGetValue(lngSout, "ORG_ID_OPERATE")
   mskOrgCode.Text = FormatMask(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE_OPERATE"), gConstOrg)
   ORG_NAME_OPERATE = gSASc.SASDGetValue(lngSout, "ORG_NAME_OPERATE")
   txtPresent_Name.Text = gSASc.SASDGetValue(lngSout, "PRESENT_NAME")
   
   txtEd2_No_In.Text = gSASc.SASDGetValue(lngSout, "ED2_NO_IN")
   txtEd2_No_Out.Text = gSASc.SASDGetValue(lngSout, "ED2_NO_OUT")
   txtMeter_Check.Text = gSASc.SASDGetValue(lngSout, "METER_CHECK")
   cboDriverName.Text = gSASc.SASDGetValue(lngSout, "DRIVER_NAME")
   cboReportName.Text = gSASc.SASDGetValue(lngSout, "REPORT_NAME")
   txtReportPosition.Text = gSASc.SASDGetValue(lngSout, "REPORT_POSITION")
   temp = gSASc.SASDGetValue(lngSout, "REPORT_DATE")
   If Len(temp) > 0 Then
      mskDate_Report.Text = UserDateToThai(temp)
   Else
      mskDate_Report.Text = gConstMskDate
   End If
   
   cboApproveName.Text = gSASc.SASDGetValue(lngSout, "APPROVE_NAME")
   txtApprovePosition.Text = gSASc.SASDGetValue(lngSout, "APPROVE_POSITION")
   
   Select Case gSASc.SASDGetValue(lngSout, "FLAG_APPROVE")
   Case "Y"    '*****อนุมัติแล้ว
      chkApprove.value = 1
      lblDate12.Visible = True
      mskDate_Approve.Visible = True
      cmdDate_Approve.Visible = True
      
      temp = gSASc.SASDGetValue(lngSout, "APPROVE_DATE")
      If Len(temp) > 0 Then
         mskDate_Approve.Text = UserDateToThai(temp)
      Else
         mskDate_Approve.Text = gConstMskDate
      End If
   Case "N"    '*****ยังไม่อนุมัติ
      chkApprove.value = 0
      lblDate12.Visible = False
      mskDate_Approve.Visible = False
      cmdDate_Approve.Visible = False
      mskDate_Approve.Text = gConstMskDate
   End Select
   
   temp = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_TYPE")
   Select Case temp
      Case CONST_REPAIR_REQ_TYPE_REPAIR
         optRepairType(0).value = True
         chkComponent.Visible = True
         temp = SASDGetValue(gSASc, lngSout, "FLAG_COMPONENT")
         If temp = "Y" Then
            chkComponent.value = 1
            chkOpenReq.Visible = False
            fraSwap1.Visible = True
            fraSwap2.Visible = False
            fraSwap3.Visible = False
            
            Select Case gSASc.SASDGetValue(lngSout, "FLAG_CHANGE_ENGINE")
               Case "Y"    '*****มีการเปลี่ยนเครื่องยนต์
                  chkChange_Engine.value = 1
                  txtEngIDFr.Text = gSASc.SASDGetValue(lngSout, "ENGINE_NUM_OLD")
                  txtEngIDTo.Text = gSASc.SASDGetValue(lngSout, "ENGINE_NUM_NEW")
                  mEngineDOH_ID_Old = SASDGetValue(gSASc, lngSout, "ENGINE_DOH_ID_OLD")
                  mskMachineNoOld.Text = Format_Machine(SASDGetValue(gSASc, lngSout, "ENGINE_DOH_NO_OLD"))
               Case "N"    '*****ไม่มีการเปลี่ยนเครื่องยนต์
                  chkChange_Engine.value = 0
                  txtEngIDFr.Text = ""
                  txtEngIDTo.Text = ""
            End Select
            If chkChange_Engine.value = 1 Then
               lblEngIDFr.Visible = True
               txtEngIDFr.Visible = True
               lblEngIDTo.Visible = True
               txtEngIDTo.Visible = True
               lblEngOld.Visible = True
               mskMachineNoOld.Visible = True
               cmdMachineNo.Visible = True
            Else
               lblEngIDFr.Visible = False
               txtEngIDFr.Visible = False
               lblEngIDTo.Visible = False
               txtEngIDTo.Visible = False
               lblEngOld.Visible = False
               mskMachineNoOld.Visible = False
               cmdMachineNo.Visible = False
            End If
         Else
            chkComponent.value = 0
            chkOpenReq.Visible = False
            fraSwap1.Visible = False
            fraSwap2.Visible = False
            fraSwap3.Visible = False
         End If
      Case CONST_REPAIR_REQ_TYPE_OVERHAUL
         optRepairType(1).value = True
         chkComponent.Visible = True
         temp = SASDGetValue(gSASc, lngSout, "FLAG_COMPONENT")
         If temp = "Y" Then
            chkComponent.value = 1
            fraSwap1.Visible = True
            fraSwap2.Visible = False
            fraSwap3.Visible = False
            
            Select Case gSASc.SASDGetValue(lngSout, "FLAG_CHANGE_ENGINE")
               Case "Y"    '*****มีการเปลี่ยนเครื่องยนต์
                  chkChange_Engine.value = 1
                  txtEngIDFr.Text = gSASc.SASDGetValue(lngSout, "ENGINE_NUM_OLD")
                  txtEngIDTo.Text = gSASc.SASDGetValue(lngSout, "ENGINE_NUM_NEW")
                  mEngineDOH_ID_Old = SASDGetValue(gSASc, lngSout, "ENGINE_DOH_ID_OLD")
                  mskMachineNoOld.Text = Format_Machine(SASDGetValue(gSASc, lngSout, "ENGINE_DOH_NO_OLD"))
               Case "N"    '*****ไม่มีการเปลี่ยนเครื่องยนต์
                  chkChange_Engine.value = 0
                  txtEngIDFr.Text = ""
                  txtEngIDTo.Text = ""
            End Select
            If chkChange_Engine.value = 1 Then
               lblEngIDFr.Visible = True
               txtEngIDFr.Visible = True
               lblEngIDTo.Visible = True
               txtEngIDTo.Visible = True
               lblEngOld.Visible = True
               mskMachineNoOld.Visible = True
               cmdMachineNo.Visible = True
            Else
               lblEngIDFr.Visible = False
               txtEngIDFr.Visible = False
               lblEngIDTo.Visible = False
               txtEngIDTo.Visible = False
               lblEngOld.Visible = False
               mskMachineNoOld.Visible = False
               cmdMachineNo.Visible = False
            End If
         Else
            chkComponent.value = 0
            fraSwap1.Visible = False
            fraSwap2.Visible = False
            fraSwap3.Visible = False
         End If
         chkOpenReq.Visible = True
         temp = SASDGetValue(gSASc, lngSout, "FLAG_OPEN_REQ")
         If temp = "Y" Then
            chkOpenReq.value = 0
         Else
            chkOpenReq.value = 1
         End If
      Case CONST_REPAIR_REQ_TYPE_COMPONENT
         optRepairType(2).value = True
         fraSwap1.Visible = False
         fraSwap2.Visible = True
         fraSwap3.Visible = True
         
         txtF126No.Text = SASDGetValue(gSASc, lngSout, "F126_NO")
         mTransID = SASDGetValue(gSASc, lngSout, "TRANS_ID")
         mPartID = SASDGetValue(gSASc, lngSout, "PART_ID")
         mTransOrderN = SASDGetValue(gSASc, lngSout, "TRANS_ORDER_N")
         
         txtPartCode.Text = SASDGetValue(gSASc, lngSout, "COMP_PART_CODE")
         txtPartName.Text = SASDGetValue(gSASc, lngSout, "COMP_PART_NAME")
         mCompPartID = SASDGetValue(gSASc, lngSout, "COMP_PART_ID")
         txtQuantity.Text = Format_Number(SASDGetValue(gSASc, lngSout, "COMP_QTY"), 0, True)
         txtUnitName.Text = SASDGetValue(gSASc, lngSout, "COMP_UNIT_NAME")
         mCompStatus = SASDGetValue(gSASc, lngSout, "COMP_STATUS")
         
         If GetLenght(mCompStatus) > 0 Then
            txtPartCode.Enabled = False
            cmdPart.Enabled = False
            txtQuantity.Enabled = False
         Else
            txtPartCode.Enabled = True
            cmdPart.Enabled = True
            txtQuantity.Enabled = True
         End If
   End Select
   
   txtCreate_User.Text = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   txtCreate_Date.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   txtUpdate_User.Text = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   txtUpdate_Date.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME"))
   
   '**********************Tab 2*********************
   temp = gSASc.SASDGetValue(lngSout, "IN_REPAIR_DATE")
   If Len(temp) > 0 Then
      mskDate_In_Repair.Text = UserDateToThai(temp)
   Else
      mskDate_In_Repair.Text = gConstMskDate
   End If
   txtIn_Meter.Text = gSASc.SASDGetValue(lngSout, "IN_METER_D")
   txtIn_Total.Text = gSASc.SASDGetValue(lngSout, "IN_METER_T")
   cboInCheckName.Text = gSASc.SASDGetValue(lngSout, "IN_CHECK_NAME")
   txtInCheckPosition.Text = gSASc.SASDGetValue(lngSout, "IN_CHECK_POSITION")
   cboInBossName.Text = gSASc.SASDGetValue(lngSout, "IN_BOSS_NAME")
   txtInBossPosition.Text = gSASc.SASDGetValue(lngSout, "IN_BOSS_POSITION")
   
   temp = gSASc.SASDGetValue(lngSout, "OUT_REPAIR_DATE")
   If Len(temp) > 0 Then
      mskDate_Out_Repair.Text = UserDateToThai(temp)
   Else
      mskDate_Out_Repair.Text = gConstMskDate
   End If
   txtOut_Meter.Text = gSASc.SASDGetValue(lngSout, "OUT_METER_D")
   txtOut_Total.Text = gSASc.SASDGetValue(lngSout, "OUT_METER_T")
   cboOutCheckName.Text = gSASc.SASDGetValue(lngSout, "OUT_CHECK_NAME")
   txtOutCheckPosition.Text = gSASc.SASDGetValue(lngSout, "OUT_CHECK_POSITION")
   cboOutBossName.Text = gSASc.SASDGetValue(lngSout, "OUT_BOSS_NAME")
   txtOutBossPosition.Text = gSASc.SASDGetValue(lngSout, "OUT_BOSS_POSITION")
   REPAIR_TYPE_ID = gSASc.SASDGetValue(lngSout, "REPAIR_TYPE_ID")
   Rep_code = gSASc.SASDGetValue(lngSout, "REPAIR_TYPE_CODE")
   Rep_name = gSASc.SASDGetValue(lngSout, "REPAIR_TYPE_NAME")
   cboRepair_Type.Text = Rep_code & "     -     " & Rep_name
   
   Select Case gSASc.SASDGetValue(lngSout, "FLAG_COLLECT_OWNER")
   Case "Y"    '*****คิดค่าใช้จ่ายที่ต้นสังกัด
      chkCollect_Owner.value = 1
   Case "N"    '*****คิดค่าใช้จ่ายที่หน่วยงานผู้ซ่อม
      chkCollect_Owner.value = 0
   End Select
   
   chkDoc_Status.value = 0
   Call chkDoc_Status_Click
   
   mDocSTATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")
   lblDocStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)
   
   Select Case gSASc.SASDGetValue(lngSout, "DOC_STATUS")
   Case "O"    '*****ยังไม่ปิดงาน
      chkDoc_Status.value = 0
      mDOC_STATUS = gReqStatus.Open
   Case "C"    '*****ปิดงาน
      chkDoc_Status.value = 1
      Call chkDoc_Status_Click
      mDOC_STATUS = gReqStatus.Close
      Select Case gSASc.SASDGetValue(lngSout, "FLAG_OBSTACLE")
      Case "Y"
         optObstacle_N.value = True
         txtObstacle.Text = gSASc.SASDGetValue(lngSout, "OBSTACLE")
         cboCloseName.Text = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
         txtClosePosition.Text = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
         temp = gSASc.SASDGetValue(lngSout, "CLOSE_DATE")
         If Len(temp) > 0 Then
            mskDate_Close.Text = UserDateToThai(temp)
         Else
            mskDate_Close.Text = gConstMskDate
         End If
      Case "N"
         optObstacle_Y.value = True
         cboClose_Y.Text = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
         txtPosition_Y.Text = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
         temp = gSASc.SASDGetValue(lngSout, "CLOSE_DATE")
         If Len(temp) > 0 Then
            mskDate_Close_y.Text = UserDateToThai(temp)
         Else
            mskDate_Close_y.Text = gConstMskDate
         End If
      End Select
   Case "A"    '*****ยังไม่ปิดงาน
      chkDoc_Status.value = 0
      mDOC_STATUS = gReqStatus.Approve
      cboClose_Y.Text = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
      txtPosition_Y.Text = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
   End Select
   
   Select Case SASDGetValue(gSASc, lngSout, "FLAG_USABLE")
      Case "Y"
         chkUsable.value = 1
      Case "N"
         chkUsable.value = 0
   End Select

   '***************GrdRepair****************
   sData = gSASc.SASDGetValue(lngSout, "COUNT_N")
   RowCount = Val(sData)

   ReDim pData(CONST_REPAIR_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_REPAIR_NUMBER) = i + 1
      pData(CONST_REPAIR_DESC) = gSASc.SASDGetValue(lngSout, "REPAIR_DESC" & "[" & i & "]")
      pData(CONST_REPAIR_EQ_SYSTEM_ID) = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_ID" & "[" & i & "]")
      pData(CONST_REPAIR_EQ_SYSTEM_CODE) = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_CODE" & "[" & i & "]")
      pData(CONST_REPAIR_EQ_SYSTEM_NAME) = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_NAME" & "[" & i & "]")
      pData(CONST_REPAIR_ESTIMATE_EXPENSE) = Format_Number(gSASc.SASDGetValue(lngSout, "ESTIMATE_EXPENSE" & "[" & i & "]"), 2, True)
      mCArray1.Add pData
   Next i

   mCGridEx1.Rebind
   
   '***************GrdP405****************
   sData = gSASc.SASDGetValue(lngSout, "P405_COUNT_M")
   RowCount = Val(sData)

   ReDim pData(CONST_P405_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_P405_DOC_ID) = gSASc.SASDGetValue(lngSout, "P405_DOC_ID" & "[" & i & "]")
      pData(CONST_P405_DOC_NO) = gSASc.SASDGetValue(lngSout, "P405_DOC_NO" & "[" & i & "]")
      temp = gSASc.SASDGetValue(lngSout, "P405_DOC_STATUS" & "[" & i & "]")
      Select Case temp
      Case gReqStatus.Close
         pData(CONST_DOC_STATUS) = CONST_WORK_STATUS_CLOSE
      Case Else
         pData(CONST_DOC_STATUS) = ""
      End Select
      mCArray2.Add pData
   Next i

   mCGridEx2.Rebind
   
   '***************GrdP104****************
   sData = gSASc.SASDGetValue(lngSout, "P104_COUNT_P")
   RowCount = Val(sData)

   ReDim pData(CONST_P104_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_P104_DOC_ID) = gSASc.SASDGetValue(lngSout, "P104_DOC_ID" & "[" & i & "]")
      pData(CONST_P104_DOC_NO) = gSASc.SASDGetValue(lngSout, "P104_DOC_NO" & "[" & i & "]")
      temp = gSASc.SASDGetValue(lngSout, "P104_DOC_STATUS" & "[" & i & "]")
      Select Case temp
      Case gReqStatus.Close
         pData(CONST_P104_DOC_STATUS) = CONST_WORK_STATUS_CLOSE
      Case Else
         pData(CONST_P104_DOC_STATUS) = ""
      End Select
      mCArray3.Add pData
   Next i

   mCGridEx3.Rebind

   '***************GrdEXP****************
   sData = gSASc.SASDGetValue(lngSout, "EXP_COUNT_Q")
   RowCount = Val(sData)

   ReDim pData(CONST_EXP_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_EXP_EQ_SYSTEM_ID) = gSASc.SASDGetValue(lngSout, "EXP_EQ_SYSTEM_ID" & "[" & i & "]")
      pData(CONST_EXP_EQ_SYSTEM_CODE) = gSASc.SASDGetValue(lngSout, "EXP_EQ_SYSTEM_CODE" & "[" & i & "]")
      pData(CONST_EXP_EQ_SYSTEM_NAME) = gSASc.SASDGetValue(lngSout, "EXP_EQ_SYSTEM_NAME" & "[" & i & "]")
      pData(CONST_EXP_EXP_AMOUNT) = Format_Number(gSASc.SASDGetValue(lngSout, "EXP_EXP_AMOUNT" & "[" & i & "]"), 2, True)
      mCArray4.Add pData
   Next i

   mCGridEx4.Rebind
   
   '***************GrdEA2****************
   sData = gSASc.SASDGetValue(lngSout, "EA2_COUNT")
   RowCount = Val(sData)

   ReDim pData(CONST_EA2_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_EA2_DOC_ID) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_ID", i)
      pData(CONST_EA2_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_NO", i)
      temp = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_STATUS", i)
      Select Case temp
         Case gReqStatus.Close
            pData(CONST_EA2_DOC_STATUS) = CONST_WORK_STATUS_CLOSE
         Case Else
            pData(CONST_EA2_DOC_STATUS) = ""
      End Select
      mCArray5.Add pData
   Next i

   mCGridEx5.Rebind
   
   GetMainData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMainData")
   err.Raise gErrhandler.LastErrNo, "GetMainData", gErrhandler.LastErrMsg
End Function

Private Function ReplaceChk(pString As String) As String
On Error GoTo ErrHandle

   If pString = "Y" Then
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

Private Function SaveAllData() As Boolean
On Error GoTo ErrHandle

   SaveAllData = False

   If Not VAlidateData Then
      GoTo BEFORE_EXIT:
   End If
   
   mCheckDisposal = "Y"
   If MainMode = Add Then
      If Not InsertRepair Then
         GoTo BEFORE_EXIT:
      End If
      
      If mCheckDisposal = "N" Then
         If Not InsertRepair Then
            GoTo BEFORE_EXIT:
         End If
      End If
   ElseIf MainMode = Edit Then
      If Not UpdateRepair Then
         GoTo BEFORE_EXIT:
      End If
      
      If mCheckDisposal = "N" Then
         If Not UpdateRepair Then
            GoTo BEFORE_EXIT:
         End If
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
   Dim cls As clsValidateCboOfficer
   
   VAlidateData = False

   If Len(Trim$(txtDoc_Id.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "เลขที่ พ.6-01"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDoc_Id.Enabled Then
         txtDoc_Id.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If mskDate(0).Text = gConstMskDate Then
      MsgBox GetMsg(Missing_Data, "วันที่ พ.6-01"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskDate(0).Text, True, , "วันที่ พ.6-01") Then
         Me.Enabled = True
         If mskDate(0).Enabled And mskDate(0).Visible Then
            mskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtPeriod.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "งวด"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtBudgetYear.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If InStr(MskMachineID.Text, "_") > 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If MskMachineID.Enabled Then
         MskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   DOH_NO_NEW = MskMachineID.Text
   If Not GetRepairReqEquip Then
      DOH_NO_NEW = ""
      GoTo BEFORE_EXIT:
   End If
      
   If DOH_ID_NEW = "" Then
      MsgBox GetMsg(Invalid_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If MskMachineID.Enabled Then
         MskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If

   If Trim$(mskOrgCode.Text) = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "เครื่องจักรกลอยู่ที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      temp_code = Left$(mskOrgCode.Text, 3)
      temp_sub = Right$(mskOrgCode.Text, 2)
      If Len(Trim$(Replace$(temp_sub, "_", ""))) = 0 Then
         temp_sub = "00"
      End If
      If Not GetOrgID(temp_code, temp_sub) Then
         GoTo BEFORE_EXIT
      End If
      mskOrgCode.Text = temp_code & "-" & temp_sub
   End If
   
   If ORG_ID_OPERATE = "" Then
      temp_code = Left$(mskOrgCode.Text, 3)
      temp_sub = Right$(mskOrgCode.Text, 2)
      If Len(Trim$(Replace$(temp_sub, "_", ""))) = 0 Then
         temp_sub = "00"
      End If
      If Not GetOrgID(temp_code, temp_sub) Then
         GoTo BEFORE_EXIT
      End If
      mskOrgCode.Text = temp_code & "-" & temp_sub
   End If
   
'   If Len(Trim$(txtPresent_Name.Text)) = 0 Then
'      MsgBox GetMsg(Missing_Data, "เสนอ"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If txtPresent_Name.Enabled Then
'         txtPresent_Name.SetFocus
'      End If
'      GoTo BEFORE_EXIT:
'   End If
   
   If optRepairType(0).value = False And optRepairType(1).value = False And optRepairType(2).value = False Then
      MsgBox GetMsg(Missing_Data, "ประเภทการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If optRepairType(0).Enabled Then
         optRepairType(0).SetFocus
      GoTo BEFORE_EXIT
      End If
   End If
   
   If optRepairType(0).value Or optRepairType(1).value Then
      If chkComponent.value And chkChange_Engine.value Then
         If Len(Trim$(txtEngIDFr.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "หมายเลขเครื่องยนต์ (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtEngIDFr.Enabled Then
               txtEngIDFr.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Len(Trim$(txtEngIDTo.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "หมายเลขเครื่องยนต์ (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtEngIDTo.Enabled Then
               txtEngIDTo.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Not Validate_Machine(mskMachineNoOld.Text, False, "เดิมเป็นของ") Then
            Me.Enabled = True
            If mskMachineNoOld.Enabled Then
               mskMachineNoOld.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf mskMachineNoOld.Text <> gConstMachineFormat8 And mskMachineNoOld.Text <> gConstMachineFormat9 Then
            If Not GetRepairReqEquip("OLD") Then
               Me.Enabled = True
               If mskMachineNoOld.Enabled Then
                  mskMachineNoOld.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   ElseIf optRepairType(2).value Then
      If Len(mTransID) = 0 Then
         MsgBox GetMsg(Missing_Data, "เลขที่ใบโอนย้าย", vbExclamation, MSG_TITLE_EXCLAMATION)
         Me.Enabled = True
         If cmdF126.Enabled Then
            cmdF126.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(mCompPartID)) = 0 Then
         MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPartCode.Enabled Then
            txtPartCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Len(Trim$(txtQuantity.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtQuantity.Enabled Then
            txtQuantity.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Not IsNumeric(Trim$(txtQuantity.Text)) Then
         MsgBox GetMsg(Invalid_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtQuantity.Enabled Then
            txtQuantity.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf CDbl(txtQuantity.Text) = 0 Then
         MsgBox GetMsg(Invalid_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtQuantity.Enabled Then
            txtQuantity.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If mskDate_Report.Text <> gConstMskDate Then  '***** วันที่ทำรายงาน
      If Not Validate_Date(mskDate_Report.Text, True, , "วันที่ทำรายงาน") Then
         Me.Enabled = True
         If mskDate_Report.Enabled And mskDate_Report.Visible Then
            mskDate_Report.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If chkChange_Engine.value = 1 Then
      If Len(Trim$(txtEngIDFr.Text)) = 0 Then   '***** หมายเลขเครื่องยนต์เก่า
         MsgBox GetMsg(Missing_Data, "หมายเลขเครื่องยนต์เก่า"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtEngIDFr.Enabled Then
            txtEngIDFr.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      If Len(Trim$(txtEngIDTo.Text)) = 0 Then   '***** หมายเลขเครื่องยนต์ใหม่
         MsgBox GetMsg(Missing_Data, "หมายเลขเครื่องยนต์ใหม่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtEngIDTo.Enabled Then
            txtEngIDTo.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Len(Trim$(txtMeter_Check.Text)) > 0 Then
      If Not IsNumeric(txtMeter_Check.Text) Or Len(Trim$(txtMeter_Check.Text)) > 9 Then
         MsgBox GetMsg(Invalid_Data, "มิเตอร์เมื่อตรวจสอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtMeter_Check.Enabled Then
            txtMeter_Check.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If GetLenght(cboApproveName.Text) > 0 Or GetLenght(txtApprovePosition.Text) > 0 Then
      If Len(Trim$(cboApproveName.Text)) = 0 Then   '***** ผู้อนุมัติ
            MsgBox GetMsg(Missing_Data, "ผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboApproveName.Enabled Then
               cboApproveName.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         If Len(Trim$(txtApprovePosition.Text)) = 0 Then   '***** ตำแหน่งผู้อนุมัติ
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtApprovePosition.Enabled Then
               txtApprovePosition.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
   End If
   
   If chkApprove.value = 1 Then
      If Len(Trim$(cboApproveName.Text)) = 0 Then   '***** ผู้อนุมัติ
         MsgBox GetMsg(Missing_Data, "ผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboApproveName.Enabled Then
            cboApproveName.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      If Len(Trim$(txtApprovePosition.Text)) = 0 Then   '***** ตำแหน่งผู้อนุมัติ
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtApprovePosition.Enabled Then
            txtApprovePosition.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      If Not Validate_Date(mskDate_Approve.Text, True, , "วันที่อนุมัติ") Then
         Me.Enabled = True
         If mskDate_Approve.Enabled And mskDate_Approve.Visible Then
            mskDate_Approve.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If DateCompare(mskDate(0).Text, mskDate_Approve.Text) < 0 Then
         MsgBox GetMsg(Invalid_Data, "วันที่อนุมัติ", "วันที่อนุมัติต้องไม่น้อยกว่าวันที่เอกสาร"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskDate_Approve.Enabled Then
            mskDate_Approve.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mCArray1.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายการที่ตรวจสอบ/ซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdRepair.Enabled Then grdRepair.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   'Validate Officer
   Set cls = New clsValidateCboOfficer
   Call cls.AddCombo(cboDriverName)
   Call cls.AddCombo(cboReportName)
   Call cls.AddCombo(cboApproveName)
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

Private Function InsertRepair() As Boolean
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
Dim error As String

   InsertRepair = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDoc_Id.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", GetBudgetYear(Trim$(mskDate(0).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", DOH_ID_NEW) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID_OPERATE", ORG_ID_OPERATE) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "PRESENT_NAME", Trim$(txtPresent_Name.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_TYPE", EncodeRepairReqType()) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_OPEN_REQ", IIf(chkOpenReq.value, "N", "Y")) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_COMPONENT", IIf(chkComponent.value, "Y", "N")) Then
      GoTo BEFORE_EXIT:
   End If
   
   If optRepairType(2).value = True Then
      If Not SASDAddVar(gSASc, pSASD, "COMP_PART_ID", Trim$(mCompPartID)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "COMP_QTY", Format_Number(Trim$(txtQuantity.Text), 0, False)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "TRANS_ID", mTransID) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "PART_ID", mPartID) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "TRANS_ORDER_N", mTransOrderN) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If chkChange_Engine.value = 1 Then
      Flag_change_engine = "Y"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_CHANGE_ENGINE", Flag_change_engine) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM_OLD", Trim$(txtEngIDFr.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM_NEW", Trim$(txtEngIDTo.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_DOH_ID_OLD", Trim$(mEngineDOH_ID_Old)) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      Flag_change_engine = "N"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_CHANGE_ENGINE", Flag_change_engine) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM_OLD", "") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM_NEW", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ED2_NO_IN", Trim$(txtEd2_No_In.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ED2_NO_OUT", Trim$(txtEd2_No_Out.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "METER_CHECK", Trim$(txtMeter_Check.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DRIVER_NAME", Trim$(cboDriverName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NAME", Trim$(cboReportName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPORT_POSITION", Trim$(txtReportPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If mskDate_Report.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", DateDMY2YMD(Trim$(mskDate_Report.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_POSITION", Trim$(txtApprovePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
      
   If chkApprove.value = 1 Then
      Flag_approve = "Y"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", DateDMY2YMD(Trim$(mskDate_Approve.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      Flag_approve = "N"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_USABLE", "N") Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "CHECK_DISPOSAL", mCheckDisposal) Then
      GoTo BEFORE_EXIT:
   End If
   
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
     If Len(Trim$(mCArray1.data(i, CONST_REPAIR_NUMBER))) <> 0 Then

         sEq_system_id = Trim$(mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_ID))
         sDesc = Trim$(mCArray1.data(i, CONST_REPAIR_DESC))
         sEstimate = Format_Number(Trim$(mCArray1.data(i, CONST_REPAIR_ESTIMATE_EXPENSE)), 2, False)
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", sEq_system_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "REPAIR_DESC", sDesc, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "ESTIMATE_EXPENSE", sEstimate, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(RowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_InsRepairReq", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   
   error = SASDGetValue(gSASc, lngSout, "ERROR")
   If error = "DISPOSAL" Then
      If Not SASDShow_Return_Insert(gSASc, lngSout, , , , , True) Then
         GoTo BEFORE_EXIT
      End If
      mCheckDisposal = "N"
   Else
      If Not SASDShow_Return_Insert(gSASc, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      DOC_NO = Trim$(txtDoc_Id.Text)
   End If
   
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
Dim rcode As Long
Dim lngSout As Long
Dim sData As String
Dim Flag_change_engine As String
Dim Flag_approve As String
Dim Doc_Status As String
Dim sEq_system_id As String
Dim sDesc As String
Dim sEstimate As String
Dim i As Long
Dim RowCount As Long
Dim error As String

Dim lngRetCode As Long
Dim strRetMsg As String

   UpdateRepair = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_ID", REPAIR_REQ_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDoc_Id.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", GetBudgetYear(Trim$(mskDate(0).Text))) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID_OLD", DOH_ID_OLD) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID_NEW", DOH_ID_NEW) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID_OPERATE", ORG_ID_OPERATE) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "PRESENT_NAME", Trim$(txtPresent_Name.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_TYPE", EncodeRepairReqType()) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_OPEN_REQ", IIf(chkOpenReq.value, "N", "Y")) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_COMPONENT", IIf(chkComponent.value, "Y", "N")) Then
      GoTo BEFORE_EXIT:
   End If
   
   If optRepairType(2).value = True Then
      If Not SASDAddVar(gSASc, pSASD, "COMP_PART_ID", Trim$(mCompPartID)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "COMP_QTY", Format_Number(Trim$(txtQuantity.Text), 0, False)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "TRANS_ID", mTransID) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "PART_ID", mPartID) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "TRANS_ORDER_N", mTransOrderN) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If chkChange_Engine.value = 1 Then
      Flag_change_engine = "Y"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_CHANGE_ENGINE", Flag_change_engine) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM_OLD", Trim$(txtEngIDFr.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM_NEW", Trim$(txtEngIDTo.Text)) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_DOH_ID_OLD", Trim$(mEngineDOH_ID_Old)) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      Flag_change_engine = "N"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_CHANGE_ENGINE", Flag_change_engine) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM_OLD", "") Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM_NEW", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ED2_NO_IN", Trim$(txtEd2_No_In.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "ED2_NO_OUT", Trim$(txtEd2_No_Out.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "METER_CHECK", Trim$(txtMeter_Check.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "DRIVER_NAME", Trim$(cboDriverName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPORT_NAME", Trim$(cboReportName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPORT_POSITION", Trim$(txtReportPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If mskDate_Report.Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", DateDMY2YMD(Trim$(mskDate_Report.Text))) Then
         GoTo BEFORE_EXIT:
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_POSITION", Trim$(txtApprovePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
      
   If chkApprove.value = 1 Then
      Flag_approve = "Y"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", DateDMY2YMD(Trim$(mskDate_Approve.Text))) Then
         GoTo BEFORE_EXIT:
      End If
      If mDOC_STATUS <> gReqStatus.Close Then
         If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", gReqStatus.Approve) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", gReqStatus.Close) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   Else
      Flag_approve = "N"
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", Flag_approve) Then
         GoTo BEFORE_EXIT:
      End If
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", "") Then
         GoTo BEFORE_EXIT:
      End If
      If mDOC_STATUS <> gReqStatus.Close Then
         If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", gReqStatus.Open) Then
            GoTo BEFORE_EXIT:
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", gReqStatus.Close) Then
            GoTo BEFORE_EXIT:
         End If
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "CHECK_DISPOSAL", mCheckDisposal) Then
      GoTo BEFORE_EXIT:
   End If
   
   'ROW_COUNT
   RowCount = 0
   For i = 1 To mCArray1.ItemCount
     If Len(Trim$(mCArray1.data(i, CONST_REPAIR_NUMBER))) <> 0 Then

         sEq_system_id = Trim$(mCArray1.data(i, CONST_REPAIR_EQ_SYSTEM_ID))
         sDesc = Trim$(mCArray1.data(i, CONST_REPAIR_DESC))
         sEstimate = Format_Number(Trim$(mCArray1.data(i, CONST_REPAIR_ESTIMATE_EXPENSE)), 2, False)
         If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", sEq_system_id, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "REPAIR_DESC", sDesc, RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "ESTIMATE_EXPENSE", sEstimate, RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1

     End If
   Next i

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(RowCount)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_UpdRepairReq1", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   error = SASDGetValue(gSASc, lngSout, "ERROR")
   If error = "DISPOSAL" Then
      If Not SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg, , , True) Then
         GoTo BEFORE_EXIT
      End If
      mCheckDisposal = "N"
   Else
      If Not SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg) Then
         GoTo BEFORE_EXIT
      End If
      
      If lngRetCode <> RET_OK Then
         GoTo BEFORE_EXIT
      End If
      
      DOC_NO = Trim$(txtDoc_Id.Text)
   End If
   
   UpdateRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRepair")
   err.Raise gErrhandler.LastErrNo, "UpdateRepair", gErrhandler.LastErrMsg
End Function

Private Sub SetMainMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim UI As control
Dim i As Integer

   Select Case Mode
   Case Enum_ScrMode.Initial
      lblDocStatus.Caption = "สถานะ -"
      fraTab.Enabled = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False
'      cmdEdit2.Enabled = False
      cmdAdd.Visible = True: cmdEdit.Visible = False
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
'      cmdSave2.Visible = False: cmdCancel2.Visible = False
      txtPresent_Name.Enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.name <> txtDoc_Id.name Then
               UI.Locked = True
               UI.TabStop = False
               UI.Text = ""
            Else
               UI.Locked = False
               UI.TabStop = True
            End If
         ElseIf TypeOf UI Is MaskEdBox Then
            If UI.name = mskOrgCode.name Then
               UI.Enabled = False
               UI.TabStop = False
               UI.Text = gConstOrgAddressFormat
            ElseIf UI.name = MskMachineID.name Then
               UI.Enabled = False
               UI.TabStop = False
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  UI.Mask = gConstMachineMask9
                  UI.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  UI.Mask = gConstMachineMask8
                  UI.Text = gConstMachineFormat8
               End If
            ElseIf UI.name = mskMachineNoOld.name Then
               UI.Enabled = False
               UI.TabStop = False
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  UI.Mask = gConstMachineMask9
                  UI.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  UI.Mask = gConstMachineMask8
                  UI.Text = gConstMachineFormat8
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
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Locked = True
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
               UI.name = cmdSearch.name Or UI.name = cmdP601.name Then
               UI.Enabled = cBoolTag(UI.tag)
            Else
               UI.Enabled = False
            End If
         End If
      Next
      If mPassData = False Then
         mCArray1.Clear
         mCGridEx1.DataClear
         mCGridEx1.Rebind
      End If
      
      mCArray2.Clear
      mCGridEx2.DataClear
      mCGridEx2.Rebind
      
      mCArray3.Clear
      mCGridEx3.DataClear
      mCGridEx3.Rebind
      
      mCArray4.Clear
      mCGridEx4.DataClear
      mCGridEx4.Rebind
      
      mCArray5.Clear
      mCGridEx5.DataClear
      mCGridEx5.Rebind
      
      fraSwap1.Visible = False
      fraSwap2.Visible = False
      fraSwap3.Visible = False
      chkComponent.Visible = False
      chkOpenReq.Visible = False
      
      If SmartTab1.Selected(0) = True Then
         cmdAdd.Visible = True
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdSearch.Visible = True
         cmdExit.Visible = True
      ElseIf SmartTab1.Selected(1) = True Then
         cmdAdd.Visible = False
         If REPAIR_REQ_ID <> "" Then
            cmdEdit.Visible = True
            cmdEdit.Enabled = True
         End If
         cmdSearch.Visible = False
         cmdExit.Visible = True
      End If
    
      cmdFactory.Visible = False
      cmdFactory.Enabled = False
      blnIsEditMode = False
      
   Case Enum_ScrMode.Add
      lblDocStatus.Caption = "สถานะ -"
      fraTab.Enabled = False
      cmdAdd.Enabled = False: cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      cmdAdd.Visible = True: cmdEdit.Visible = False
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      txtPresent_Name.Enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = False
            UI.TabStop = True
            UI.Text = ""
         ElseIf TypeOf UI Is MaskEdBox Then
            If UI.name = mskOrgCode.name Then
               UI.Enabled = True
               UI.TabStop = True
            ElseIf UI.name = MskMachineID.name Then
               UI.Enabled = True
               UI.TabStop = True
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  UI.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  UI.Text = gConstMachineFormat8
               End If
            ElseIf UI.name = mskMachineNoOld.name Then
               UI.Enabled = True
               UI.TabStop = True
               If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                  UI.Text = gConstMachineFormat9
               Else ' นอกเงินทุน
                  UI.Text = gConstMachineFormat8
               End If
            Else
               UI.Enabled = True
               UI.TabStop = True
               UI.Text = gConstMskDate
            End If
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboBox Then
            UI.Locked = False
            UI.TabStop = True
            UI.listindex = -1
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Locked = False
            UI.Enabled = True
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
            ElseIf UI.name = "cmdP601" Then
               UI.Enabled = False
            Else
               UI.Enabled = cBoolTag(UI.tag)
            End If
         End If
      Next
      If mPassData = False Then
         mCArray1.Clear
         mCGridEx1.DataClear
         mCGridEx1.Rebind
      End If
      
      mCArray2.Clear
      mCGridEx2.DataClear
      mCGridEx2.Rebind
      
      mCArray3.Clear
      mCGridEx3.DataClear
      mCGridEx3.Rebind
      
      mCArray4.Clear
      mCGridEx4.DataClear
      mCGridEx4.Rebind
      
      mCArray5.Clear
      mCGridEx5.DataClear
      mCGridEx5.Rebind
      
      chkChange_Engine.Enabled = False
      
      optRepairType(0).value = True
      fraSwap1.Visible = False
      fraSwap2.Visible = False
      fraSwap3.Visible = False
      chkComponent.Visible = True
      chkOpenReq.Visible = False
      
      cmdFactory.Visible = False
      cmdFactory.Enabled = False
      blnIsEditMode = False
      
   Case Enum_ScrMode.Edit
      fraTab.Enabled = False
      cmdAdd.Enabled = False: cmdEdit.Enabled = False
      cmdDelete.Enabled = False: cmdSearch.Enabled = False
      cmdPrint.Enabled = False
      cmdAdd.Visible = False: cmdEdit.Visible = True
      cmdDelete.Visible = False: cmdSearch.Visible = True
      cmdPrint.Visible = False: cmdSave.Visible = False
      cmdCancel.Visible = False: cmdExit.Visible = True
      txtPresent_Name.Enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = False
            UI.TabStop = True
         ElseIf TypeOf UI Is MaskEdBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is GridEX Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboBox Then
            UI.Locked = False
            UI.TabStop = True
         ElseIf TypeOf UI Is ComboSelect Then
            UI.Locked = False
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is CheckBox Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is OptionButton Then
            UI.Enabled = True
            UI.TabStop = True
         ElseIf TypeOf UI Is CommandButton Then
            If UI.name = cmdEdit.name Then
               UI.Enabled = False
            ElseIf UI.name = "cmdP601" Then
               UI.Enabled = False
            Else
               UI.Enabled = cBoolTag(UI.tag)
            End If
         End If
      Next
      
      optRepairType(0).Enabled = False
      optRepairType(1).Enabled = False
      optRepairType(2).Enabled = False
      
      If mDOC_STATUS = "C" Then
         chkUsable.Enabled = False
         mskDate_In_Repair.Enabled = False
         cmdDate_In_Repair.Enabled = False
      End If
      
      Call chkDoc_Status_Click
      
      'If optRepairType(1).value = True Then
      '   cboRepair_Type.listindex = 7
      '   cboRepair_Type.Locked = True
      'ElseIf optRepairType(2).value = True Then
      '   cboRepair_Type.listindex = 2
      '   cboRepair_Type.Locked = True
      'End If
      
      If optRepairType(1).value = True Then
         For i = 0 To cboRepair_Type.ListCount - 1
            If cboRepair_Type.ItemData(i) = mRepairTypeOverhaulID Then
               cboRepair_Type.listindex = i
               Exit For
            End If
         Next i
         cboRepair_Type.Locked = True
      ElseIf optRepairType(2).value = True Then
         For i = 0 To cboRepair_Type.ListCount - 1
            If cboRepair_Type.ItemData(i) = mRepairTypeComponentID Then
               cboRepair_Type.listindex = i
               Exit For
            End If
         Next i
         cboRepair_Type.Locked = True
      End If
      
      If Len(mCompStatus) = 0 Then
         cmdF126.Enabled = True
         txtPartCode.Locked = False
         cmdPart.Enabled = True
         txtQuantity.Locked = False
      Else
         cmdF126.Enabled = False
         txtPartCode.Locked = True
         cmdPart.Enabled = False
         txtQuantity.Locked = True
      End If
      
      If SmartTab1.Selected(1) = True Then
         MskMachineID.Enabled = False
         cmdMachineID.Enabled = False
         mskOrgCode.Enabled = False
         cmdOrg_Id_Operate.Enabled = False
         txtPresent_Name.Locked = True
         mskDate(0).Enabled = False
         cmdDate_Work.Enabled = False
         txtDoc_Id.Locked = True
         cmdP601.Enabled = False
         optRepairType(0).Enabled = False
         optRepairType(1).Enabled = False
         optRepairType(2).Enabled = False
         chkComponent.Enabled = False
         chkOpenReq.Enabled = False
         txtPartCode.Locked = True
         cmdPart.Enabled = False
         txtQuantity.Locked = True
         chkChange_Engine.Enabled = False
         txtEngIDTo.Locked = True
         mskMachineNoOld.Enabled = False
         cmdMachineNo.Enabled = False
      End If
      
      If optRepairType.Item(1).value Then
            cmdFactory.Visible = True
            cmdFactory.Enabled = True
      Else
            cmdFactory.Visible = False
            cmdFactory.Enabled = False
      End If
      blnIsEditMode = True
      
   Case Enum_ScrMode.Ready
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.name <> txtDoc_Id.name Then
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
            UI.Enabled = True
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
      
      fraTab.Enabled = True
      cmdP601.Enabled = cBoolTag(cmdP601.tag)
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdExit.Enabled = True
      
      If SmartTab1.Selected(0) = True Then
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdSearch.Visible = True
         cmdPrint.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
      ElseIf SmartTab1.Selected(1) = True Then
         cmdAdd.Visible = False
         cmdEdit.Visible = True
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
      End If
'      cmdAdd.Visible = True: cmdEdit.Visible = True
'      cmdDelete.Visible = True: cmdSearch.Visible = True
'      cmdPrint.Visible = True: cmdSave.Visible = False
'      cmdCancel.Visible = False: cmdExit.Visible = True
      
      If optRepairType.Item(1).value Then
            cmdFactory.Visible = True
            cmdFactory.Enabled = True
      Else
            cmdFactory.Visible = False
            cmdFactory.Enabled = False
      End If
      blnIsEditMode = False
    
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMainMode")
   err.Raise gErrhandler.LastErrNo, "SetMainMode", gErrhandler.LastErrMsg
End Sub

Private Function DeleteRepair() As Boolean
On Error GoTo ErrHandle
Dim mServiceName As String
Dim lngSin As Long
Dim lngSout As Long

   DeleteRepair = False
   
   mServiceName = "E4_DelRepairReq"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_ID", REPAIR_REQ_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", DOH_ID_NEW) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout) Then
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

Private Function Validate_Repair2() As Boolean
On Error GoTo ErrHandle

   Validate_Repair2 = False
   
   If REPAIR_REQ_ID = "" Then
      MsgBox GetMsg(Missing_Data, "Id พ.6-01"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDoc_Id.Enabled Then
         txtDoc_Id.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If DOH_ID_NEW = "" Then
      MsgBox GetMsg(Missing_Data, "รหัสอ้างอิงของหมายเลขรหัสกรม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If MskMachineID.Enabled Then
         MskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Trim$(mskDate_In_Repair.Text) = gConstMskDate Then
      MsgBox GetMsg(Missing_Data, "วันที่เข้าซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskDate_In_Repair.Enabled Then
         mskDate_In_Repair.SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(mskDate_In_Repair.Text, True, , "วันที่เข้าซ่อม") Then
         Me.Enabled = True
         If mskDate_In_Repair.Enabled And mskDate_In_Repair.Visible Then
            mskDate_In_Repair.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(mskDate_Out_Repair.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate_Out_Repair.Text, True, , "วันที่ซ่อมเสร็จ") Then
         Me.Enabled = True
         If mskDate_Out_Repair.Enabled And mskDate_Out_Repair.Visible Then
            mskDate_Out_Repair.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If DateCompare(mskDate_In_Repair, mskDate_Out_Repair) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ซ่อมเสร็จ", "วันที่ซ่อมเสร็จต้องมากกว่าวันที่เข้าซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskDate_Out_Repair.Enabled And mskDate_Out_Repair.Visible Then
            mskDate_Out_Repair.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtIn_Meter.Text)) > 0 Then
      If Not IsNumeric(txtIn_Meter.Text) Or Len(Trim$(txtIn_Meter.Text)) > 9 Then
         MsgBox GetMsg(Invalid_Data, "มิเตอร์เข้าซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtIn_Meter.Enabled Then
            txtIn_Meter.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(cboInCheckName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ผู้ตรวจสอบเข้า"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboInCheckName.Enabled Then
         cboInCheckName.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtInCheckPosition.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจสอบเข้า"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtInCheckPosition.Enabled Then
         txtInCheckPosition.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Len(Trim$(txtOut_Meter.Text)) > 0 Then
      If Not IsNumeric(txtOut_Meter.Text) Or Len(Trim$(txtOut_Meter.Text)) > 9 Then
         MsgBox GetMsg(Invalid_Data, "มิเตอร์ซ่อมเสร็จ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtOut_Meter.Enabled Then
            txtOut_Meter.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(cboRepair_Type.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ประเภทการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboRepair_Type.Enabled Then
         cboRepair_Type.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If cboRepair_Type.Text = "      -      " Then
      MsgBox GetMsg(Missing_Data, "ประเภทการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboRepair_Type.Enabled Then
         cboRepair_Type.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If ListIndexID(cboRepair_Type) = -1 Then
      MsgBox GetMsg(Invalid_Data, "ประเภทการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboRepair_Type.Enabled Then
         cboRepair_Type.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
      'Check กลุ่มการซ่อม
   If (optRepairType(0).value Or optRepairType(2).value) And cboRepair_Type.ItemData(ListIndexID(cboRepair_Type)) = mRepairTypeOverhaulID Then
      MsgBox GetMsg(Invalid_Data, "ประเภทการซ่อม", " ไม่สามารถเลือกประเภทการซ่อม 'ซ่อมปรับปรุงสภาพ' ได้  ในกลุ่มการซ่อม 'ซ่อมทั่วไป' หรือ 'ซ่อม Component'"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   ElseIf optRepairType(1).value And cboRepair_Type.ItemData(ListIndexID(cboRepair_Type)) <> mRepairTypeOverhaulID Then
      MsgBox GetMsg(Invalid_Data, "ประเภทการซ่อม", " ไม่สามารถเลือกประเภทการซ่อมอื่นๆ นอกจาก 'ซ่อมปรับปรุงสภาพ' ได้ ในกลุ่มการซ่อม 'ซ่อมปรับปรุงสภาพ'"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   ElseIf optRepairType(0).value And (cboRepair_Type.ItemData(ListIndexID(cboRepair_Type)) = mRepairTypeComponentID Or cboRepair_Type.ItemData(ListIndexID(cboRepair_Type)) = mRepairTypeOverhaulID) Then
      MsgBox GetMsg(Invalid_Data, "ประเภทการซ่อม", " ไม่สามารถเลือกประเภทการซ่อม 'ซ่อมปรับปรุงสภาพ' หรือ 'ซ่อม Component' ได้  ในกลุ่มการซ่อม 'ซ่อมทั่วไป'"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   Validate_Repair2 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Repair2")
   err.Raise gErrhandler.LastErrNo, "Validate_Repair2", gErrhandler.LastErrMsg
End Function

Private Function CheckStatus() As Boolean
On Error GoTo ErrHandle

   CheckStatus = False
   
   If chkDoc_Status.value = 1 Then     '*******ปิดงาน
      If chkApprove.value = 0 Then     '*******ต้องทำการอนุมัติก่อน
         MsgBox GetMsg(Missing_Data, "อนุมัติการซ่อม ก่อนจะทำการปิดงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT:
      End If
      
      If Trim$(mskDate_Out_Repair.Text) = gConstMskDate Then    '***** วันที่ซ่อมเสร็จ
         MsgBox GetMsg(Missing_Data, "วันที่ซ่อมเสร็จ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskDate_Out_Repair.Enabled Then
            mskDate_Out_Repair.SetFocus
         End If
         GoTo BEFORE_EXIT:
      Else
         If Not Validate_Date(mskDate_Out_Repair.Text, True, , "วันที่ซ่อมเสร็จ") Then
            Me.Enabled = True
            If mskDate_Out_Repair.Enabled And mskDate_Out_Repair.Visible Then
               mskDate_Out_Repair.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      End If
      
      If optRepairType(2).value <> True Then
         If Len(Trim$(txtOut_Meter.Text)) = 0 Then     '******** ต้องทำการกรอกเลขมิเตอร์ปิดงาน
            MsgBox GetMsg(Missing_Data, "เลขมิเตอร์ปิดงาน ก่อนจะทำการปิดงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtOut_Meter.Enabled Then
               txtOut_Meter.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      End If
      
      If Len(Trim$(cboOutCheckName.Text)) = 0 Then     '******** ชื่อผู้ตรวจสอบ
         MsgBox GetMsg(Missing_Data, "ชื่อผู้ตรวจสอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboOutCheckName.Enabled Then
            cboOutCheckName.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      If Len(Trim$(txtOutCheckPosition.Text)) = 0 Then     '******** ตำแหน่งผู้ตรวจสอบ
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจสอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtOutCheckPosition.Enabled Then
            txtOutCheckPosition.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      
      If optObstacle_Y.value = True Then
         If Len(Trim$(cboClose_Y.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboClose_Y.Enabled Then
               cboClose_Y.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Len(Trim$(txtPosition_Y.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtPosition_Y.Enabled Then
               txtPosition_Y.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Trim$(mskDate_Close_y.Text) = gConstMskDate Then
            MsgBox GetMsg(Missing_Data, "วันที่หัวหน้าหน่วยซ่อมลงนาม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskDate_Close_y.Enabled Then
               mskDate_Close_y.SetFocus
            End If
            GoTo BEFORE_EXIT:
         Else
            If Not Validate_Date(mskDate_Close_y.Text, True, , "วันที่หัวหน้าหน่วยซ่อมลงนาม") Then
               Me.Enabled = True
               If mskDate_Close_y.Enabled And mskDate_Close_y.Visible Then
                  mskDate_Close_y.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskDate(0), mskDate_Close_y) < 0 Then
               MsgBox GetMsg(No_Data_Match, "วันที่ปิดงาน", "วันที่ปิดงานต้องมากกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate_Close_y.Enabled And mskDate_Close_y.Visible Then
                  mskDate_Close_y.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Else
         If Len(Trim$(txtObstacle.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "อุปสรรค"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtObstacle.Enabled Then
               txtObstacle.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Len(Trim$(cboCloseName.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboCloseName.Enabled Then
               cboCloseName.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Len(Trim$(txtClosePosition.Text)) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ควบคุมการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtClosePosition.Enabled Then
               txtClosePosition.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
         
         If Trim$(mskDate_Close.Text) = gConstMskDate Then
            MsgBox GetMsg(Missing_Data, "วันที่หัวหน้าหน่วยซ่อมลงนาม"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskDate_Close.Enabled Then
               mskDate_Close.SetFocus
            End If
            GoTo BEFORE_EXIT:
         Else
            If Not Validate_Date(mskDate_Close.Text, True, , "วันที่หัวหน้าหน่วยซ่อมลงนาม") Then
               Me.Enabled = True
               If mskDate_Close.Enabled And mskDate_Close.Visible Then
                  mskDate_Close.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskDate(0), mskDate_Close) < 0 Then
               MsgBox GetMsg(No_Data_Match, "วันที่ปิดงาน", "วันที่ปิดงานต้องมากกว่าวันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate_Close.Enabled And mskDate_Close.Visible Then
                  mskDate_Close.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If
   CheckStatus = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckStatus")
   err.Raise gErrhandler.LastErrNo, "CheckStatus", gErrhandler.LastErrMsg
End Function

Private Sub LoadDataRepairType()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim mRecordCount As Long
   Dim Rep_code As String
   Dim Rep_name As String
   Dim Rep_id As Long
   Dim Status As String
   
   strServiceName = "E4_LstRepairType"
   strServiceOption = "1"
   
   cboRepair_Type.Clear

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   mRecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))

   For i = 1 To mRecordCount

      lngRow = i - 1
      Status = SASDGetValue_Array(gSASc, lngSout, "STATUS", lngRow)
      If Status = "Y" Then
         Rep_code = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_CODE", lngRow)
         Rep_name = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_NAME", lngRow)
         Rep_id = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_ID", lngRow)
         
         If Rep_code <> gConstREPAIR_TYPE_EMERGENCY Then
            '*******************ADD IN COMBO*******************
            cboRepair_Type.AddItem (Rep_code & "     -     " & Rep_name)
            cboRepair_Type.ItemData(cboRepair_Type.NewIndex) = Rep_id
            If Rep_code = "O" Then
               mRepairTypeOverhaulID = Rep_id
            ElseIf Rep_code = "B" Then
               mRepairTypeComponentID = Rep_id
            End If
         End If
      End If
   Next i
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRepairType")
   err.Raise gErrhandler.LastErrNo, "ListRepairType", gErrhandler.LastErrMsg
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

Private Sub SetTextFromIndex(cbo As ComboBox, ListIndexEx As Long)
On Error GoTo ErrHandle
Dim i As Long
   
   If ListIndexEx <> -1 Then
      If cbo.ListCount - 1 >= ListIndexEx Then
         cbo.Text = cbo.List(ListIndexEx)
      Else
         cbo.Text = ""
      End If
   Else
      cbo.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextFromIndex")
   err.Raise gErrhandler.LastErrNo, "SetTextFromIndex", gErrhandler.LastErrMsg
End Sub

Private Function SearchTextCombo(Combo1 As ComboBox, pData As Long) As String
On Error GoTo ErrHandle

   Combo1.listindex = pData
   Call SetTextFromIndex(Combo1, pData)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchTextCombo")
   err.Raise gErrhandler.LastErrNo, "SearchTextCombo", gErrhandler.LastErrMsg
End Function

Private Function GetEngineNum() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   GetEngineNum = False
   
   strServiceName = "E1_GetEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(MskMachineID.Text, "-", "")) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   DOH_ID_NEW = gSASc.SASDGetValue(lngSout, "DOH_ID")
   txtEngIDFr.Text = gSASc.SASDGetValue(lngSout, "ENGINE_NUM")
   txtMachineBrand.Text = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
   txtMachineRelease.Text = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
   
   GetEngineNum = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEngineNum")
   err.Raise gErrhandler.LastErrNo, "GetEngineNum", gErrhandler.LastErrMsg
End Function

Private Function GetRepairReqEquip(Optional ByVal pOption As String = "") As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strTmp As String

   GetRepairReqEquip = False
   
   strServiceName = "E4_GetRepairReqEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If optRepairType(2).value = True Then
      strTmp = "5"
   Else
      strTmp = "1"
   End If
   
   If pOption = "OLD" Then
      strTmp = "5"
   End If
   
   '************* เลข 1 : ค้นหาเครื่องจักรกลเพื่อซ่อม ******************
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strTmp) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If pOption = "OLD" Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(mskMachineNoOld.Text, "-", "")) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(DOH_NO_NEW, "-", "")) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If pOption = "OLD" Then
      mEngineDOH_ID_Old = SASDGetValue(gSASc, lngSout, "DOH_ID")
   Else
      DOH_ID_NEW = gSASc.SASDGetValue(lngSout, "DOH_ID")
      EQ_MAKE_CODE = gSASc.SASDGetValue(lngSout, "EQ_MAKE_CODE")
      txtMachineBrand.Text = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
      EQ_MODEL_CODE = gSASc.SASDGetValue(lngSout, "EQ_MODEL_CODE")
      txtMachineRelease.Text = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
      RENT_ORG_ID = gSASc.SASDGetValue(lngSout, "RENT_ORG_ID")
   End If
   
   GetRepairReqEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetRepairReqEquip")
   err.Raise gErrhandler.LastErrNo, "GetRepairReqEquip", gErrhandler.LastErrMsg
End Function

Private Function GetOrgID(code As String, codeSub As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim strServiceName As String

   GetOrgID = False
   
   strServiceName = "E1_GetOrg"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_INT_TYPE", gOrgIntType.Internal) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE", code) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_SUBCODE", codeSub) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   ORG_ID_OPERATE = gSASc.SASDGetValue(lngSout, "ORG_ID")
   
   GetOrgID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrgID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub SetNewReport()
On Error GoTo ErrHandle

   MainMode = Add
   Call SetMainMode(MainMode)
   Call SetMode(Me, Add)
   Call SetRepairMode
   MskMachineID.Text = mDoh_No431
   DOH_NO_NEW = mDoh_No431
   If Not GetRepairReqEquip Then
      DOH_NO_NEW = ""
   End If
   chkChange_Engine.Enabled = True
   ORG_ID = mOrg_ID431
   mskOrgCode.Text = mOrg_No431
   mCGridEx1.Rebind
   Call FillDataRepair

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetNewReport")
   err.Raise gErrhandler.LastErrNo, "SetNewReport", gErrhandler.LastErrMsg
End Sub

Private Sub txtEstimate_Expense_GotFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtEstimate_Expense, 2, False)
   Call SetHighLightTextBox(txtEstimate_Expense)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimate_Expense_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEstimate_Expense_LostFocus()
On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtEstimate_Expense, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimate_Expense_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInBossPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtInBossPosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInBossPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInCheckPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtInCheckPosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInCheckPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtIn_Meter_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtIn_Meter)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtIn_Meter_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtIn_Meter_LostFocus()
On Error GoTo ErrHandle

   If Len(Trim$(txtIn_Total.Text)) = 0 Then
      txtIn_Total.Text = txtIn_Meter.Text
   End If
   
   If Not IsNumeric(txtIn_Total.Text) Then
      txtIn_Total.Text = txtIn_Meter.Text
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtIn_Meter_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMeter_Check_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMeter_Check)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMeter_Check_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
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

Private Sub txtOutBossPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOutBossPosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOutBossPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOutCheckPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOutCheckPosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOutCheckPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOut_Meter_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOut_Meter)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOut_Meter_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOut_Meter_LostFocus()
On Error GoTo ErrHandle

   If Len(Trim$(txtOut_Total.Text)) = 0 Then
      txtOut_Total.Text = txtOut_Meter.Text
   End If
   
   If Not IsNumeric(txtOut_Total.Text) Then
      txtOut_Total.Text = txtOut_Meter.Text
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOut_Meter_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle

   mCompPartID = ""
   txtPartName.Text = ""
   txtQuantity.Text = ""
   txtUnitName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_Y_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPosition_Y)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_Y_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPresent_Name_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPresent_Name)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPresent_Name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRepair_desc_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRepair_Desc)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRepair_Desc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdatePlanEquipMeter() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strNo As String

   UpdatePlanEquipMeter = False
   
   strServiceName = "E3_UpdPlanEquipMeter"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(DOH_NO_NEW, "-", "")) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_None(gSASc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePlanEquipMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePlanEquipMeter")
   err.Raise gErrhandler.LastErrNo, "UpdatePlanEquipMeter", gErrhandler.LastErrMsg
End Function

Private Function GetRepairReqMeter(pYear As String, pDay As String, txt1 As SmartTextBox, txt2 As SmartTextBox) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strNo As String

   GetRepairReqMeter = False
   
   strServiceName = "E4_GetRepairReqMeter"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", DOH_ID_NEW) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", pYear) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DAY", pDay) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_List(gSASc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If

   txt1.Text = gSASc.SASDGetValue(lngSout, "METER_D")
   txt2.Text = gSASc.SASDGetValue(lngSout, "METER_T")
   
   GetRepairReqMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetRepairReqMeter")
   err.Raise gErrhandler.LastErrNo, "GetRepairReqMeter", gErrhandler.LastErrMsg
End Function

Private Sub SumPrice()
On Error GoTo ErrHandle
Dim i As Long
Dim total As Double
   
   For i = 1 To mCArray4.ItemCount
      total = total + Format_Number(mCArray4.data(grdEXP.RowIndex(i), CONST_EXP_EXP_AMOUNT), 2, False)
   Next i

   txtTotal.Text = Format_Number(total, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumPrice")
   err.Raise gErrhandler.LastErrNo, "SumPrice", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAllData()
On Error GoTo ErrHandle
Dim UI As control

   For Each UI In Controls
      If TypeOf UI Is SmartTextBox Then
         If UI.name <> txtDoc_Id.name Then
            UI.Text = ""
         End If
      ElseIf TypeOf UI Is MaskEdBox Then
         If UI.name = mskOrgCode.name Then
            UI.Text = gConstOrgAddressFormat
         ElseIf UI.name = MskMachineID.name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               MskMachineID.Mask = gConstMachineMask9
               MskMachineID.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               MskMachineID.Mask = gConstMachineMask8
               MskMachineID.Text = gConstMachineFormat8
            End If
         Else
            UI.Text = gConstMskDate
         End If
      ElseIf TypeOf UI Is ComboBox Then
         UI.Text = ""
      ElseIf TypeOf UI Is ComboSelect Then
         UI.listindex = -1
         UI.Text = ""
      ElseIf TypeOf UI Is CheckBox Then
         UI.value = 0
      ElseIf TypeOf UI Is OptionButton Then
         UI.value = 0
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
   
   mTransID = ""
   mPartID = ""
   mTransOrderN = ""
   
   lblDocStatus.Caption = "สถานะ -"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub

Private Sub txtReportPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtReportPosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReportPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetColor(blueColor As Boolean)
On Error GoTo ErrHandle
   
   If blueColor = True Then
      Label26.ForeColor = BLUE_COLOR
      
      If optRepairType(2).value <> True Then
         Label24.ForeColor = BLUE_COLOR
         Label28.ForeColor = BLUE_COLOR
      End If
      
      Frame6.ForeColor = BLUE_COLOR
      Label8.ForeColor = BLUE_COLOR
   Else
      Label26.ForeColor = BLACK_COLOR
      Label24.ForeColor = BLACK_COLOR
      Label28.ForeColor = BLACK_COLOR
      Frame6.ForeColor = BLACK_COLOR
      Label8.ForeColor = BLACK_COLOR
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetColor")
   err.Raise gErrhandler.LastErrNo, "SetColor", gErrhandler.LastErrMsg
End Sub

Private Function EncodeRepairReqType() As String
On Error GoTo ErrHandle
   
   If optRepairType(0).value Then
      EncodeRepairReqType = CONST_REPAIR_REQ_TYPE_REPAIR
   ElseIf optRepairType(1).value Then
      EncodeRepairReqType = CONST_REPAIR_REQ_TYPE_OVERHAUL
   ElseIf optRepairType(2).value Then
      EncodeRepairReqType = CONST_REPAIR_REQ_TYPE_COMPONENT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeRepairReqType")
   err.Raise gErrhandler.LastErrNo, "EncodeRepairReqType", gErrhandler.LastErrMsg
End Function

Private Function GetLastRepReqSign() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceName As String
   
   GetLastRepReqSign = False
   
   strServiceName = "E4_GetLastRepReqSign"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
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
   
   cboDriverName.Text = SASDGetValue(gSASc, lngSout, "DRIVER_NAME")
   cboReportName.Text = SASDGetValue(gSASc, lngSout, "REPORT_NAME")
   txtReportPosition.Text = SASDGetValue(gSASc, lngSout, "REPORT_POSITION")
   cboApproveName.Text = SASDGetValue(gSASc, lngSout, "APPROVE_NAME")
   txtApprovePosition.Text = SASDGetValue(gSASc, lngSout, "APPROVE_POSITION")
   cboInCheckName.Text = SASDGetValue(gSASc, lngSout, "IN_CHECK_NAME")
   txtInCheckPosition.Text = SASDGetValue(gSASc, lngSout, "IN_CHECK_POSITION")
   cboInBossName.Text = SASDGetValue(gSASc, lngSout, "IN_BOSS_NAME")
   txtInBossPosition.Text = SASDGetValue(gSASc, lngSout, "IN_BOSS_POSITION")
   cboOutCheckName.Text = SASDGetValue(gSASc, lngSout, "OUT_CHECK_NAME")
   txtOutCheckPosition.Text = SASDGetValue(gSASc, lngSout, "OUT_CHECK_POSITION")
   cboOutBossName.Text = SASDGetValue(gSASc, lngSout, "OUT_BOSS_NAME")
   txtOutBossPosition.Text = SASDGetValue(gSASc, lngSout, "OUT_BOSS_POSITION")
   cboClose_Y.Text = SASDGetValue(gSASc, lngSout, "CLOSE_NAME")
   txtPosition_Y.Text = SASDGetValue(gSASc, lngSout, "CLOSE_POSITION")
   cboCloseName.Text = SASDGetValue(gSASc, lngSout, "CLOSE_NAME")
   txtClosePosition.Text = SASDGetValue(gSASc, lngSout, "CLOSE_POSITION")
   
   GetLastRepReqSign = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastRepReqSign")
   err.Raise gErrhandler.LastErrNo, "GetLastRepReqSign", gErrhandler.LastErrMsg
End Function

Private Sub cboReportName_Click()
   txtReportPosition.Text = cboReportName.Text2
End Sub

Private Sub cboReportName_Change()
   txtReportPosition.Text = cboReportName.Text2
End Sub

Private Sub cboApproveName_Click()
   txtApprovePosition.Text = cboApproveName.Text2
End Sub

Private Sub cboApproveName_Change()
   txtApprovePosition.Text = cboApproveName.Text2
End Sub

Private Sub cboInCheckName_Click()
   txtInCheckPosition.Text = cboInCheckName.Text2
End Sub

Private Sub cboInCheckName_Change()
   txtInCheckPosition.Text = cboInCheckName.Text2
End Sub

Private Sub cboInBossName_Click()
   txtInBossPosition.Text = cboInBossName.Text2
End Sub

Private Sub cboInBossName_Change()
   txtInBossPosition.Text = cboInBossName.Text2
End Sub

Private Sub cboOutCheckName_Click()
   txtOutCheckPosition.Text = cboOutCheckName.Text2
End Sub

Private Sub cboOutCheckName_Change()
   txtOutCheckPosition.Text = cboOutCheckName.Text2
End Sub

Private Sub cboOutBossName_Click()
   txtOutBossPosition.Text = cboOutBossName.Text2
End Sub

Private Sub cboOutBossName_Change()
   txtOutBossPosition.Text = cboOutBossName.Text2
End Sub

Private Sub cboCloseName_Click()
   txtClosePosition.Text = cboCloseName.Text2
End Sub

Private Sub cboCloseName_Change()
   txtClosePosition.Text = cboCloseName.Text2
End Sub

Private Sub cboClose_Y_Click()
   txtPosition_Y.Text = cboClose_Y.Text2
End Sub

Private Sub cboClose_Y_Change()
   txtPosition_Y.Text = cboClose_Y.Text2
End Sub

Private Function DecodeDocStatus(Status As String) As String
On Error GoTo ErrHandle
   
   Select Case Status
      Case "O"
         DecodeDocStatus = "จัดทำเอกสาร"
      Case "A"
         DecodeDocStatus = "อนุมัติ"
      Case "C"
         DecodeDocStatus = "ปิดงาน"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
