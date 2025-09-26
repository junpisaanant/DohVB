VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSSR801 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   11040
   ClientLeft      =   900
   ClientTop       =   1545
   ClientWidth     =   15000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   11040
   ScaleWidth      =   15000
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "823-824-D02"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   12
      Left            =   8760
      TabIndex        =   155
      Top             =   7200
      Width           =   4965
      Begin VB.Frame Frame10 
         BackColor       =   &H00C0FFFF&
         Height          =   3705
         Left            =   120
         TabIndex        =   156
         Top             =   240
         Width           =   4750
         Begin VB.ComboBox cboProductType 
            Height          =   315
            Index           =   1
            Left            =   1575
            Style           =   2  'Dropdown List
            TabIndex        =   378
            Top             =   2790
            Width           =   2085
         End
         Begin VB.CommandButton cmdCalen_822 
            Height          =   315
            Index           =   0
            Left            =   2820
            Picture         =   "frmEMSSR801.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   159
            TabStop         =   0   'False
            Top             =   630
            Width           =   365
         End
         Begin VB.CommandButton cmdCalen_822 
            Height          =   315
            Index           =   1
            Left            =   2820
            Picture         =   "frmEMSSR801.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   161
            TabStop         =   0   'False
            Top             =   990
            Width           =   365
         End
         Begin VB.CommandButton cmdFindOrg_823 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2250
            TabIndex        =   165
            TabStop         =   0   'False
            Top             =   1702
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_823 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2250
            TabIndex        =   163
            TabStop         =   0   'False
            Top             =   1342
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type823 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2250
            TabIndex        =   169
            TabStop         =   0   'False
            Top             =   2422
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type823 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2250
            TabIndex        =   167
            TabStop         =   0   'False
            Top             =   2062
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgDesc_823 
            Height          =   315
            Index           =   1
            Left            =   2640
            TabIndex        =   294
            TabStop         =   0   'False
            Top             =   1710
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtOrgDesc_823 
            Height          =   315
            Index           =   0
            Left            =   2640
            TabIndex        =   295
            TabStop         =   0   'False
            Top             =   1350
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtDescEq_Type823 
            Height          =   315
            Index           =   1
            Left            =   2640
            TabIndex        =   296
            TabStop         =   0   'False
            Top             =   2430
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtDescEq_Type823 
            Height          =   315
            Index           =   0
            Left            =   2640
            TabIndex        =   297
            TabStop         =   0   'False
            Top             =   2070
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtEq_Type823 
            Height          =   315
            Index           =   1
            Left            =   1575
            TabIndex        =   168
            Top             =   2430
            Width           =   660
            _ExtentX        =   1164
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
         Begin EMS.SmartTextBox txtEq_Type823 
            Height          =   315
            Index           =   0
            Left            =   1575
            TabIndex        =   166
            Top             =   2070
            Width           =   660
            _ExtentX        =   1164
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
         Begin EMS.SmartTextBox txtYear_823 
            Height          =   315
            Left            =   1580
            TabIndex        =   157
            Top             =   270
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
         Begin MSMask.MaskEdBox mskDate_823 
            Height          =   315
            Index           =   0
            Left            =   1580
            TabIndex        =   158
            Top             =   630
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_823 
            Height          =   315
            Index           =   1
            Left            =   1575
            TabIndex        =   160
            Top             =   990
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_823 
            Height          =   315
            Index           =   0
            Left            =   1575
            TabIndex        =   162
            Top             =   1350
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_823 
            Height          =   315
            Index           =   1
            Left            =   1575
            TabIndex        =   164
            Top             =   1710
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblProductType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มครุภัณท์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   675
            TabIndex        =   379
            Top             =   2850
            Width           =   840
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   215
            TabIndex        =   304
            Top             =   300
            Width           =   1305
         End
         Begin VB.Label Label60 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "วันที่จำหน่าย จาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   320
            TabIndex        =   303
            Top             =   690
            Width           =   1200
         End
         Begin VB.Label Label61 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1340
            TabIndex        =   302
            Top             =   1050
            Width           =   180
         End
         Begin VB.Label Label70 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1335
            TabIndex        =   301
            Top             =   1770
            Width           =   180
         End
         Begin VB.Label Label71 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   255
            TabIndex        =   300
            Top             =   1410
            Width           =   1260
         End
         Begin VB.Label lblEq_Type823 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Index           =   1
            Left            =   1335
            TabIndex        =   299
            Top             =   2490
            Width           =   180
         End
         Begin VB.Label lblEq_Type823 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประเภทเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   45
            TabIndex        =   298
            Top             =   2130
            Width           =   1470
         End
      End
      Begin VB.Label Label73 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3660
         TabIndex        =   362
         Top             =   4530
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "818-D01"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   6
      Left            =   5520
      TabIndex        =   101
      Top             =   7080
      Width           =   4965
      Begin VB.Frame Frame9 
         BackColor       =   &H00C0FFFF&
         Height          =   2385
         Left            =   120
         TabIndex        =   102
         Top             =   240
         Width           =   4750
         Begin VB.ComboBox cboProductType 
            Height          =   315
            Index           =   0
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   376
            Top             =   1430
            Width           =   2085
         End
         Begin VB.CommandButton cmdFindOwner_818 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2055
            TabIndex        =   107
            TabStop         =   0   'False
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOwner_818 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2055
            TabIndex        =   105
            TabStop         =   0   'False
            Top             =   680
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAddressOwner_818 
            Height          =   315
            Index           =   1
            Left            =   2445
            TabIndex        =   289
            Top             =   1050
            Width           =   2235
            _ExtentX        =   3942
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
         Begin EMS.SmartTextBox txtDescAddressOwner_818 
            Height          =   315
            Index           =   0
            Left            =   2445
            TabIndex        =   290
            Top             =   680
            Width           =   2235
            _ExtentX        =   3942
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
         Begin EMS.SmartTextBox txtYear_818 
            Height          =   315
            Left            =   1500
            TabIndex        =   103
            Top             =   300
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
         Begin MSMask.MaskEdBox MskAddressOwner_818 
            Height          =   315
            Index           =   0
            Left            =   1380
            TabIndex        =   104
            Top             =   680
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskAddressOwner_818 
            Height          =   315
            Index           =   1
            Left            =   1380
            TabIndex        =   106
            Top             =   1050
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblProductType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มครุภัณท์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   510
            TabIndex        =   377
            Top             =   1490
            Width           =   840
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   293
            Top             =   360
            Width           =   1350
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   90
            TabIndex        =   292
            Top             =   740
            Width           =   1260
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1170
            TabIndex        =   291
            Top             =   1110
            Width           =   180
         End
      End
      Begin VB.Label Label52 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   217
         Top             =   4800
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "826"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   13
      Left            =   11040
      TabIndex        =   185
      Top             =   6810
      Width           =   4965
      Begin VB.Frame Frame5 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แบ่งตาม"
         ForeColor       =   &H00FF0000&
         Height          =   960
         Index           =   7
         Left            =   120
         TabIndex        =   373
         Top             =   2610
         Width           =   4725
         Begin VB.OptionButton optDailyYear 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปี"
            Height          =   240
            Left            =   1110
            TabIndex        =   375
            Top             =   420
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton optBetweenYear 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ระหว่างปี"
            Height          =   240
            Left            =   2475
            TabIndex        =   374
            Top             =   420
            Width           =   1305
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00C0FFFF&
         Height          =   2355
         Left            =   120
         TabIndex        =   186
         Top             =   240
         Width           =   4725
         Begin VB.CommandButton cmdFindOrg_819 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2175
            TabIndex        =   191
            TabStop         =   0   'False
            Top             =   1110
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_819 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   2175
            TabIndex        =   189
            TabStop         =   0   'False
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type819 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2175
            TabIndex        =   193
            TabStop         =   0   'False
            Top             =   1485
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type819 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   2175
            TabIndex        =   195
            TabStop         =   0   'False
            Top             =   1860
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqDesc_819 
            Height          =   315
            Index           =   2
            Left            =   2595
            TabIndex        =   244
            Top             =   1485
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtEqDesc_819 
            Height          =   315
            Index           =   3
            Left            =   2595
            TabIndex        =   245
            Top             =   1860
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgDesc_819 
            Height          =   315
            HelpContextID   =   1
            Index           =   2
            Left            =   2595
            TabIndex        =   246
            Top             =   1110
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgDesc_819 
            Height          =   315
            Index           =   3
            Left            =   2595
            TabIndex        =   247
            Top             =   720
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtEq_819 
            Height          =   315
            Index           =   2
            Left            =   1485
            TabIndex        =   192
            Top             =   1485
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEq_819 
            Height          =   315
            Index           =   3
            Left            =   1485
            TabIndex        =   194
            Top             =   1860
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtBudgetYear826 
            Height          =   315
            Left            =   1485
            TabIndex        =   187
            Top             =   330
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
         Begin MSMask.MaskEdBox mskOrg_819 
            Height          =   315
            Index           =   2
            Left            =   1485
            TabIndex        =   190
            Top             =   1110
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_819 
            Height          =   315
            Index           =   3
            Left            =   1485
            TabIndex        =   188
            Top             =   720
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label92 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Left            =   120
            TabIndex        =   252
            Top             =   690
            Width           =   1320
         End
         Begin VB.Label Label75 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1260
            TabIndex        =   251
            Top             =   1155
            Width           =   180
         End
         Begin VB.Label Label78 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1260
            TabIndex        =   250
            Top             =   1905
            Width           =   180
         End
         Begin VB.Label Label80 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   249
            Top             =   375
            Width           =   1305
         End
         Begin VB.Label Label77 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Left            =   150
            TabIndex        =   248
            Top             =   1440
            Width           =   1290
         End
      End
      Begin VB.Label Label74 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   221
         Top             =   4800
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "830"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   15
      Left            =   11880
      TabIndex        =   196
      Top             =   5160
      Width           =   4965
      Begin VB.Frame Frame15 
         BackColor       =   &H00C0FFFF&
         Height          =   2205
         Left            =   90
         TabIndex        =   197
         Top             =   240
         Width           =   4750
         Begin VB.CommandButton cmdEq_Type819 
            Caption         =   "..."
            Height          =   315
            Index           =   6
            Left            =   2190
            TabIndex        =   203
            TabStop         =   0   'False
            Top             =   1350
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type819 
            Caption         =   "..."
            Height          =   315
            Index           =   7
            Left            =   2190
            TabIndex        =   201
            TabStop         =   0   'False
            Top             =   885
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqDesc_819 
            Height          =   315
            Index           =   6
            Left            =   2610
            TabIndex        =   339
            Top             =   1350
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtEqDesc_819 
            Height          =   315
            Index           =   7
            Left            =   2610
            TabIndex        =   340
            Top             =   885
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtEq_819 
            Height          =   315
            Index           =   6
            Left            =   1515
            TabIndex        =   202
            Top             =   1350
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEq_819 
            Height          =   315
            Index           =   7
            Left            =   1515
            TabIndex        =   200
            Top             =   885
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtBudgetYear830 
            Height          =   315
            Left            =   1515
            TabIndex        =   198
            Top             =   390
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
         Begin EMS.SmartTextBox txtTimeNo830 
            Height          =   315
            Left            =   3390
            TabIndex        =   199
            Top             =   390
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin VB.Label Label86 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Left            =   135
            TabIndex        =   344
            Top             =   840
            Width           =   1290
         End
         Begin VB.Label Label88 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   343
            Top             =   450
            Width           =   1305
         End
         Begin VB.Label Label89 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1245
            TabIndex        =   342
            Top             =   1410
            Width           =   180
         End
         Begin VB.Label Label90 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2880
            TabIndex        =   341
            Top             =   450
            Width           =   420
         End
      End
      Begin VB.Label Label91 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   223
         Top             =   4800
         Width           =   1200
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "827-829"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   14
      Left            =   9420
      TabIndex        =   170
      Top             =   7140
      Width           =   4965
      Begin VB.Frame Frame12 
         BackColor       =   &H00C0FFFF&
         Height          =   2625
         Left            =   120
         TabIndex        =   171
         Top             =   240
         Width           =   4750
         Begin VB.CommandButton cmdEq_Type819 
            Caption         =   "..."
            Height          =   315
            Index           =   4
            Left            =   2160
            TabIndex        =   181
            TabStop         =   0   'False
            Top             =   2130
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type819 
            Caption         =   "..."
            Height          =   315
            Index           =   5
            Left            =   2160
            TabIndex        =   179
            TabStop         =   0   'False
            Top             =   1635
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_819 
            Caption         =   "..."
            Height          =   315
            Index           =   4
            Left            =   2160
            TabIndex        =   175
            TabStop         =   0   'False
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_819 
            Caption         =   "..."
            Height          =   315
            Index           =   5
            Left            =   2160
            TabIndex        =   177
            TabStop         =   0   'False
            Top             =   1140
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqDesc_819 
            Height          =   315
            Index           =   4
            Left            =   2580
            TabIndex        =   315
            Top             =   2130
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtEqDesc_819 
            Height          =   315
            Index           =   5
            Left            =   2580
            TabIndex        =   316
            Top             =   1635
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgDesc_819 
            Height          =   315
            HelpContextID   =   1
            Index           =   4
            Left            =   2580
            TabIndex        =   317
            Top             =   690
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgDesc_819 
            Height          =   315
            Index           =   5
            Left            =   2580
            TabIndex        =   318
            Top             =   1140
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtEq_819 
            Height          =   315
            Index           =   4
            Left            =   1485
            TabIndex        =   180
            Top             =   2130
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEq_819 
            Height          =   315
            Index           =   5
            Left            =   1485
            TabIndex        =   178
            Top             =   1635
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1485
            TabIndex        =   172
            Top             =   240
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
         Begin MSMask.MaskEdBox mskOrg_819 
            Height          =   315
            Index           =   4
            Left            =   1485
            TabIndex        =   174
            Top             =   690
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_819 
            Height          =   315
            Index           =   5
            Left            =   1485
            TabIndex        =   176
            Top             =   1140
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtTimeNo 
            Height          =   315
            Left            =   3300
            TabIndex        =   173
            Top             =   240
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin VB.Label Label68 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   135
            TabIndex        =   324
            Top             =   645
            Width           =   1290
         End
         Begin VB.Label Label79 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00000000&
            Height          =   525
            Left            =   135
            TabIndex        =   323
            Top             =   1530
            Width           =   1290
         End
         Begin VB.Label Label82 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   322
            Top             =   270
            Width           =   1305
         End
         Begin VB.Label Label83 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1245
            TabIndex        =   321
            Top             =   2190
            Width           =   180
         End
         Begin VB.Label Label84 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1245
            TabIndex        =   320
            Top             =   1200
            Width           =   180
         End
         Begin VB.Label Label87 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2820
            TabIndex        =   319
            Top             =   300
            Width           =   420
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แบ่งตาม"
         ForeColor       =   &H00FF0000&
         Height          =   960
         Index           =   6
         Left            =   120
         TabIndex        =   182
         Top             =   3030
         Width           =   4750
         Begin VB.OptionButton OptType_825 
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสศูนย์เครื่องจักรกล"
            Height          =   315
            Index           =   1
            Left            =   585
            TabIndex        =   183
            Top             =   405
            Value           =   -1  'True
            Width           =   1860
         End
         Begin VB.OptionButton OptType_825 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ปีงบประมาณ"
            Height          =   315
            Index           =   2
            Left            =   2760
            TabIndex        =   184
            Top             =   405
            Width           =   1260
         End
      End
      Begin VB.Label Label85 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   222
         Top             =   4800
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "จน.2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   11
      Left            =   8160
      TabIndex        =   147
      Top             =   7140
      Width           =   4965
      Begin VB.Frame Frame14 
         BackColor       =   &H00C0FFFF&
         Height          =   2355
         Left            =   120
         TabIndex        =   148
         Top             =   240
         Width           =   4750
         Begin VB.CommandButton cmdFindIdJN2 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2685
            TabIndex        =   152
            TabStop         =   0   'False
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOwnerJN2 
            Caption         =   "..."
            Height          =   315
            Left            =   2025
            TabIndex        =   150
            TabStop         =   0   'False
            Top             =   450
            Width           =   375
         End
         Begin VB.CommandButton cmdMachineF802 
            Caption         =   "..."
            Height          =   325
            Left            =   3390
            TabIndex        =   154
            TabStop         =   0   'False
            Top             =   1440
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAddressOwnerJN2 
            Height          =   315
            Left            =   2445
            TabIndex        =   335
            Top             =   450
            Width           =   2235
            _ExtentX        =   3942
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
         Begin MSMask.MaskEdBox MskOrgJN2 
            Height          =   315
            Left            =   1350
            TabIndex        =   149
            Top             =   450
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskMachineF802 
            Height          =   330
            Left            =   2100
            TabIndex        =   153
            Top             =   1470
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtJN2 
            Height          =   315
            Left            =   1350
            TabIndex        =   151
            Top             =   960
            Width           =   1245
            _ExtentX        =   2196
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
         Begin VB.Label Label57 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "เลขที่ จน.2"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   315
            TabIndex        =   338
            Top             =   990
            Width           =   975
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   3
            Left            =   30
            TabIndex        =   337
            Top             =   480
            Width           =   1290
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   4
            Left            =   165
            TabIndex        =   336
            Top             =   1470
            Width           =   1860
         End
      End
      Begin VB.Label Label58 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   220
         Top             =   4800
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "จน.1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   10
      Left            =   7650
      TabIndex        =   141
      Top             =   7140
      Width           =   4965
      Begin VB.Frame Frame7 
         BackColor       =   &H00C0FFFF&
         Height          =   2265
         Left            =   120
         TabIndex        =   142
         Top             =   240
         Width           =   4750
         Begin VB.CommandButton cmdFindOwnerJN1 
            Caption         =   "..."
            Height          =   315
            Left            =   2190
            TabIndex        =   144
            TabStop         =   0   'False
            Top             =   390
            Width           =   375
         End
         Begin VB.CommandButton cmdFindIdJN1 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   2820
            TabIndex        =   146
            TabStop         =   0   'False
            Top             =   900
            Width           =   375
         End
         Begin EMS.SmartTextBox txtJN1 
            Height          =   315
            Left            =   1485
            TabIndex        =   145
            Top             =   900
            Width           =   1275
            _ExtentX        =   2249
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
         Begin EMS.SmartTextBox txtDescAddressOwnerJN1 
            Height          =   315
            Left            =   2670
            TabIndex        =   274
            Top             =   390
            Width           =   1950
            _ExtentX        =   3440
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
         Begin MSMask.MaskEdBox MskOrgJN1 
            Height          =   285
            Left            =   1485
            TabIndex        =   143
            Top             =   405
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "เลขที่ จน.1"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   390
            TabIndex        =   276
            Top             =   930
            Width           =   975
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   275
            Top             =   420
            Width           =   1260
         End
      End
      Begin VB.Label Label55 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   219
         Top             =   4800
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "821-822"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   9
      Left            =   6810
      TabIndex        =   127
      Top             =   7140
      Width           =   4965
      Begin VB.Frame Frame11 
         BackColor       =   &H00C0FFFF&
         Height          =   3135
         Left            =   120
         TabIndex        =   128
         Top             =   240
         Width           =   4750
         Begin VB.CommandButton cmdFindOrg_821 
            Caption         =   "..."
            Height          =   360
            Index           =   1
            Left            =   2190
            TabIndex        =   136
            TabStop         =   0   'False
            Top             =   1747
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_821 
            Caption         =   "..."
            Height          =   360
            Index           =   0
            Left            =   2190
            TabIndex        =   134
            TabStop         =   0   'False
            Top             =   1357
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type821 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2190
            TabIndex        =   138
            TabStop         =   0   'False
            Top             =   2152
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type821 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2190
            TabIndex        =   140
            TabStop         =   0   'False
            Top             =   2542
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen_821 
            Height          =   360
            Index           =   0
            Left            =   2700
            Picture         =   "frmEMSSR801.frx":0E00
            Style           =   1  'Graphical
            TabIndex        =   130
            TabStop         =   0   'False
            Top             =   390
            Width           =   420
         End
         Begin VB.CommandButton cmdCalen_821 
            Height          =   360
            Index           =   1
            Left            =   2700
            Picture         =   "frmEMSSR801.frx":1500
            Style           =   1  'Graphical
            TabIndex        =   132
            TabStop         =   0   'False
            Top             =   840
            Width           =   420
         End
         Begin EMS.SmartTextBox txtEqDesc_821 
            Height          =   315
            Index           =   1
            Left            =   2610
            TabIndex        =   305
            Top             =   2550
            Width           =   1980
            _ExtentX        =   3493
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
         Begin EMS.SmartTextBox txtEqDesc_821 
            Height          =   315
            Index           =   0
            Left            =   2610
            TabIndex        =   306
            Top             =   2160
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgDesc_821 
            Height          =   315
            Index           =   1
            Left            =   2610
            TabIndex        =   307
            Top             =   1770
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgDesc_821 
            Height          =   315
            Index           =   0
            Left            =   2610
            TabIndex        =   308
            Top             =   1380
            Width           =   1980
            _ExtentX        =   3493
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
         Begin EMS.SmartTextBox txtEq_821 
            Height          =   315
            Index           =   1
            Left            =   1470
            TabIndex        =   139
            Top             =   2550
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEq_821 
            Height          =   315
            Index           =   0
            Left            =   1470
            TabIndex        =   137
            Top             =   2160
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskOrg_821 
            Height          =   285
            Index           =   0
            Left            =   1470
            TabIndex        =   133
            Top             =   1395
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_821 
            Height          =   285
            Index           =   1
            Left            =   1470
            TabIndex        =   135
            Top             =   1785
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_821 
            Height          =   285
            Index           =   0
            Left            =   1425
            TabIndex        =   129
            Top             =   428
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_821 
            Height          =   285
            Index           =   1
            Left            =   1425
            TabIndex        =   131
            Top             =   878
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label40 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   465
            TabIndex        =   314
            Top             =   1800
            Width           =   915
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Left            =   90
            TabIndex        =   313
            Top             =   1335
            Width           =   1290
         End
         Begin VB.Label Label42 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Index           =   0
            Left            =   120
            TabIndex        =   312
            Top             =   2115
            Width           =   1290
         End
         Begin VB.Label Label43 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   165
            TabIndex        =   311
            Top             =   2580
            Width           =   1215
         End
         Begin VB.Label Label44 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   435
            TabIndex        =   310
            Top             =   893
            Width           =   915
         End
         Begin VB.Label Label45 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "วันที่จำหน่าย จาก"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   120
            TabIndex        =   309
            Top             =   443
            Width           =   1260
         End
      End
      Begin VB.Label Label54 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3660
         TabIndex        =   218
         Top             =   4830
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "819-820"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   7
      Left            =   5970
      TabIndex        =   108
      Top             =   7140
      Width           =   4875
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Height          =   4155
         Left            =   90
         TabIndex        =   109
         Top             =   300
         Width           =   4725
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แบ่งตาม"
            ForeColor       =   &H00FF0000&
            Height          =   960
            Index           =   0
            Left            =   150
            TabIndex        =   110
            Top             =   120
            Width           =   4450
            Begin VB.OptionButton OptType_819 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ศูนย์เครื่องจักรกล"
               Height          =   315
               Index           =   0
               Left            =   330
               TabIndex        =   111
               Top             =   405
               Value           =   -1  'True
               Width           =   1560
            End
            Begin VB.OptionButton OptType_819 
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสประเภทเครื่องจักรกล"
               Height          =   315
               Index           =   1
               Left            =   2190
               TabIndex        =   112
               Top             =   405
               Width           =   2160
            End
         End
         Begin VB.CommandButton cmdEq_Type819 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2235
            TabIndex        =   122
            TabStop         =   0   'False
            Top             =   2790
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type819 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2235
            TabIndex        =   120
            TabStop         =   0   'False
            Top             =   2385
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_819 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2235
            TabIndex        =   116
            TabStop         =   0   'False
            Top             =   1650
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_819 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2235
            TabIndex        =   118
            TabStop         =   0   'False
            Top             =   2040
            Width           =   375
         End
         Begin VB.Frame fraOption 
            BackColor       =   &H00C0FFFF&
            ForeColor       =   &H00FF0000&
            Height          =   690
            Left            =   1395
            TabIndex        =   123
            Top             =   3195
            Width           =   3225
            Begin VB.OptionButton optFlag 
               BackColor       =   &H00C0FFFF&
               Caption         =   "จำหน่าย"
               Height          =   240
               Index           =   1
               Left            =   1380
               TabIndex        =   125
               Top             =   240
               Width           =   915
            End
            Begin VB.OptionButton optFlag 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ยังไม่จำหน่าย"
               Height          =   240
               Index           =   0
               Left            =   60
               TabIndex        =   124
               Top             =   240
               Width           =   1320
            End
            Begin VB.OptionButton optFlag 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ทั้งหมด"
               Height          =   240
               Index           =   2
               Left            =   2340
               TabIndex        =   126
               Top             =   240
               Value           =   -1  'True
               Width           =   825
            End
         End
         Begin EMS.SmartTextBox txtEqDesc_819 
            Height          =   315
            Index           =   1
            Left            =   2670
            TabIndex        =   224
            Top             =   2790
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtEqDesc_819 
            Height          =   315
            Index           =   0
            Left            =   2670
            TabIndex        =   225
            Top             =   2415
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgDesc_819 
            Height          =   315
            HelpContextID   =   1
            Index           =   1
            Left            =   2670
            TabIndex        =   226
            Top             =   2040
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgDesc_819 
            Height          =   315
            Index           =   0
            Left            =   2670
            TabIndex        =   227
            Top             =   1650
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtEq_819 
            Height          =   315
            Index           =   1
            Left            =   1515
            TabIndex        =   121
            Top             =   2790
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEq_819 
            Height          =   315
            Index           =   0
            Left            =   1515
            TabIndex        =   119
            Top             =   2415
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtSeq_819 
            Height          =   315
            Left            =   2790
            TabIndex        =   114
            Top             =   1200
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtyear_819 
            Height          =   315
            Left            =   1515
            TabIndex        =   113
            Top             =   1200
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
         Begin MSMask.MaskEdBox mskOrg_819 
            Height          =   285
            Index           =   0
            Left            =   1515
            TabIndex        =   115
            Top             =   1680
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_819 
            Height          =   285
            Index           =   1
            Left            =   1515
            TabIndex        =   117
            Top             =   2040
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label28 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2340
            TabIndex        =   232
            Top             =   1245
            Width           =   840
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   255
            TabIndex        =   231
            Top             =   2835
            Width           =   1215
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Left            =   210
            TabIndex        =   230
            Top             =   2340
            Width           =   1290
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Left            =   30
            TabIndex        =   229
            Top             =   1635
            Width           =   1440
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   525
            TabIndex        =   228
            Top             =   2085
            Width           =   915
         End
         Begin VB.Label Label27 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   495
            Left            =   120
            TabIndex        =   233
            Top             =   1245
            Width           =   1920
         End
      End
      Begin VB.Label Label53 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   364
         Top             =   4680
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "816-817"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   8
      Left            =   4890
      TabIndex        =   86
      Top             =   7320
      Width           =   4965
      Begin VB.Frame Frame8 
         BackColor       =   &H00C0FFFF&
         Height          =   4035
         Left            =   120
         TabIndex        =   87
         Top             =   300
         Width           =   4750
         Begin VB.CommandButton cmdFindEq_816 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2235
            TabIndex        =   99
            TabStop         =   0   'False
            Top             =   2677
            Width           =   375
         End
         Begin VB.CommandButton cmdFindEq_816 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2250
            TabIndex        =   97
            TabStop         =   0   'False
            Top             =   2182
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_816 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2235
            TabIndex        =   93
            TabStop         =   0   'False
            Top             =   1275
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_816 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2235
            TabIndex        =   95
            TabStop         =   0   'False
            Top             =   1725
            Width           =   375
         End
         Begin VB.ComboBox cboDisType 
            Height          =   315
            ItemData        =   "frmEMSSR801.frx":1C00
            Left            =   1530
            List            =   "frmEMSSR801.frx":1C10
            Style           =   2  'Dropdown List
            TabIndex        =   100
            Top             =   3225
            Width           =   2940
         End
         Begin VB.CommandButton cmdCalen_817 
            Height          =   360
            Left            =   2805
            Picture         =   "frmEMSSR801.frx":1C67
            Style           =   1  'Graphical
            TabIndex        =   89
            TabStop         =   0   'False
            Top             =   300
            Width           =   420
         End
         Begin EMS.SmartTextBox txtEqDesc_816 
            Height          =   315
            Index           =   1
            Left            =   2655
            TabIndex        =   277
            Top             =   2685
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtEqDesc_816 
            Height          =   315
            Index           =   0
            Left            =   2655
            TabIndex        =   278
            Top             =   2190
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtOrgDesc_816 
            Height          =   315
            Index           =   1
            Left            =   2655
            TabIndex        =   279
            Top             =   1725
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtOrgDesc_816 
            Height          =   315
            Index           =   0
            Left            =   2655
            TabIndex        =   280
            Top             =   1275
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtEq_816 
            Height          =   315
            Index           =   1
            Left            =   1530
            TabIndex        =   98
            Top             =   2685
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtEq_816 
            Height          =   315
            Index           =   0
            Left            =   1530
            TabIndex        =   96
            Top             =   2190
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtSeq_816 
            Height          =   315
            Left            =   2910
            TabIndex        =   91
            Top             =   780
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtYear_816 
            Height          =   315
            Left            =   1560
            TabIndex        =   90
            Top             =   795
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
         Begin MSMask.MaskEdBox mskOrg_816 
            Height          =   285
            Index           =   0
            Left            =   1530
            TabIndex        =   92
            Top             =   1290
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_816 
            Height          =   285
            Index           =   1
            Left            =   1530
            TabIndex        =   94
            Top             =   1740
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_817 
            Height          =   285
            Left            =   1530
            TabIndex        =   88
            Top             =   338
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label33 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   2475
            TabIndex        =   288
            Top             =   825
            Width           =   840
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   255
            TabIndex        =   287
            Top             =   2715
            Width           =   1215
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   180
            TabIndex        =   286
            Top             =   2145
            Width           =   1290
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   555
            TabIndex        =   285
            Top             =   1755
            Width           =   915
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   210
            TabIndex        =   284
            Top             =   1230
            Width           =   1260
         End
         Begin VB.Label Label38 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   180
            TabIndex        =   283
            Top             =   825
            Width           =   1320
         End
         Begin VB.Label Label39 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประเภทการอนุมัติ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   180
            TabIndex        =   282
            Top             =   3255
            Width           =   1320
         End
         Begin VB.Label lbl817 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ "
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   60
            TabIndex        =   281
            Top             =   360
            Width           =   1440
         End
      End
      Begin VB.Label Label51 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   216
         Top             =   4800
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "815"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   5
      Left            =   4200
      TabIndex        =   79
      Top             =   7080
      Width           =   4965
      Begin VB.Frame Frame17 
         BackColor       =   &H00C0FFFF&
         Height          =   2355
         Left            =   120
         TabIndex        =   80
         Top             =   270
         Width           =   4750
         Begin VB.CommandButton cmdFindOrg_812 
            Caption         =   "..."
            Height          =   330
            Index           =   2
            Left            =   2130
            TabIndex        =   85
            TabStop         =   0   'False
            Top             =   1417
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_812 
            Caption         =   "..."
            Height          =   330
            Index           =   3
            Left            =   2130
            TabIndex        =   83
            TabStop         =   0   'False
            Top             =   922
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear_815 
            Height          =   315
            Left            =   1440
            TabIndex        =   81
            Top             =   390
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
         Begin EMS.SmartTextBox txtOrgDesc_812 
            Height          =   315
            Index           =   2
            Left            =   2550
            TabIndex        =   357
            TabStop         =   0   'False
            Top             =   1425
            Width           =   2085
            _ExtentX        =   3678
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
         Begin EMS.SmartTextBox txtOrgDesc_812 
            Height          =   315
            Index           =   3
            Left            =   2550
            TabIndex        =   358
            TabStop         =   0   'False
            Top             =   930
            Width           =   2085
            _ExtentX        =   3678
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
         Begin MSMask.MaskEdBox mskOrg_812 
            Height          =   285
            Index           =   2
            Left            =   1440
            TabIndex        =   84
            Top             =   1440
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_812 
            Height          =   285
            Index           =   3
            Left            =   1440
            TabIndex        =   82
            Top             =   945
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label81 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   60
            TabIndex        =   361
            Top             =   885
            Visible         =   0   'False
            Width           =   1320
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   75
            TabIndex        =   360
            Top             =   450
            Width           =   1305
         End
         Begin VB.Label Label72 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1200
            TabIndex        =   359
            Top             =   1485
            Width           =   180
         End
      End
      Begin VB.Label Label50 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   215
         Top             =   4800
         Width           =   1200
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1050
         TabIndex        =   208
         Top             =   1260
         Width           =   3615
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "812-814"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   4
      Left            =   3360
      TabIndex        =   65
      Top             =   7140
      Width           =   4965
      Begin VB.Frame Frame6 
         BackColor       =   &H00C0FFFF&
         Height          =   2985
         Left            =   120
         TabIndex        =   66
         Top             =   240
         Width           =   4725
         Begin VB.CommandButton cmdEq_Type812 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2235
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   1297
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type812 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2235
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   1665
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen_812 
            Height          =   360
            Left            =   2775
            Picture         =   "frmEMSSR801.frx":2367
            Style           =   1  'Graphical
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   210
            Width           =   420
         End
         Begin VB.CommandButton cmdFindOrg_812 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2235
            TabIndex        =   76
            TabStop         =   0   'False
            Top             =   2040
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_812 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2235
            TabIndex        =   78
            TabStop         =   0   'False
            Top             =   2430
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgDesc_812 
            Height          =   315
            Index           =   1
            Left            =   2655
            TabIndex        =   263
            TabStop         =   0   'False
            Top             =   2445
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtOrgDesc_812 
            Height          =   315
            Index           =   0
            Left            =   2655
            TabIndex        =   264
            TabStop         =   0   'False
            Top             =   2055
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtDescEq_Type812 
            Height          =   315
            Index           =   1
            Left            =   2655
            TabIndex        =   265
            Top             =   1680
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtDescEq_Type812 
            Height          =   315
            Index           =   0
            Left            =   2655
            TabIndex        =   266
            Top             =   1305
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtEq_Type812 
            Height          =   315
            Index           =   1
            Left            =   1530
            TabIndex        =   73
            Top             =   1680
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtEq_Type812 
            Height          =   315
            Index           =   0
            Left            =   1545
            TabIndex        =   71
            Top             =   1305
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtYear_812 
            Height          =   315
            Left            =   1530
            TabIndex        =   69
            Top             =   765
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
         Begin EMS.SmartTextBox txtSeq_812 
            Height          =   315
            Left            =   2865
            TabIndex        =   70
            Top             =   765
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate_812 
            Height          =   285
            Left            =   1545
            TabIndex        =   67
            Top             =   240
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_812 
            Height          =   285
            Index           =   0
            Left            =   1545
            TabIndex        =   75
            Top             =   2070
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_812 
            Height          =   285
            Index           =   1
            Left            =   1545
            TabIndex        =   77
            Top             =   2460
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label76 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   180
            TabIndex        =   273
            Top             =   2010
            Width           =   1320
         End
         Begin VB.Label Label4 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   165
            TabIndex        =   272
            Top             =   795
            Width           =   1320
         End
         Begin VB.Label Label18 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00000000&
            Height          =   180
            Left            =   2385
            TabIndex        =   271
            Top             =   832
            Width           =   840
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Left            =   195
            TabIndex        =   270
            Top             =   1260
            Width           =   1290
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   390
            TabIndex        =   269
            Top             =   1710
            Width           =   1095
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ "
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   30
            TabIndex        =   268
            Top             =   285
            Width           =   1440
         End
         Begin VB.Label Label69 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   1305
            TabIndex        =   267
            Top             =   2505
            Width           =   180
         End
      End
      Begin VB.Label Label49 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   214
         Top             =   4800
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "809-811"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   2
      Left            =   2430
      TabIndex        =   52
      Top             =   7260
      Width           =   4965
      Begin VB.Frame Frame16 
         BackColor       =   &H00C0FFFF&
         Height          =   3675
         Left            =   90
         TabIndex        =   53
         Top             =   240
         Width           =   4750
         Begin VB.CommandButton cmdFindOrg_809 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2205
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   1800
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_809 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2205
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   1425
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type809 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2205
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   2190
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type809 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2205
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   2580
            Visible         =   0   'False
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEq_809 
            Height          =   315
            Index           =   1
            Left            =   1500
            TabIndex        =   63
            Top             =   2595
            Visible         =   0   'False
            Width           =   660
            _ExtentX        =   1164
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
         Begin EMS.SmartTextBox txtEq_809 
            Height          =   315
            Index           =   0
            Left            =   1500
            TabIndex        =   61
            Top             =   2190
            Visible         =   0   'False
            Width           =   660
            _ExtentX        =   1164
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
         Begin EMS.SmartTextBox txtOrgDesc_809 
            Height          =   315
            Index           =   1
            Left            =   2640
            TabIndex        =   346
            TabStop         =   0   'False
            Top             =   1815
            Visible         =   0   'False
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtOrgDesc_809 
            Height          =   315
            Index           =   0
            Left            =   2640
            TabIndex        =   347
            TabStop         =   0   'False
            Top             =   1433
            Visible         =   0   'False
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin MSMask.MaskEdBox mskOrg_809 
            Height          =   285
            Index           =   0
            Left            =   1500
            TabIndex        =   57
            Top             =   1448
            Visible         =   0   'False
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_809 
            Height          =   285
            Index           =   1
            Left            =   1500
            TabIndex        =   59
            Top             =   1830
            Visible         =   0   'False
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtEqDesc_809 
            Height          =   315
            Index           =   1
            Left            =   2640
            TabIndex        =   348
            TabStop         =   0   'False
            Top             =   2595
            Visible         =   0   'False
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtEqDesc_809 
            Height          =   315
            Index           =   0
            Left            =   2640
            TabIndex        =   349
            TabStop         =   0   'False
            Top             =   2205
            Visible         =   0   'False
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CommandButton cmdCalen 
            Height          =   360
            Left            =   3210
            Picture         =   "frmEMSSR801.frx":2A67
            Style           =   1  'Graphical
            TabIndex        =   345
            TabStop         =   0   'False
            Top             =   300
            Width           =   420
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   285
            Left            =   1920
            TabIndex        =   54
            Top             =   338
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear_809 
            Height          =   315
            Left            =   2010
            TabIndex        =   55
            Top             =   855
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
         Begin EMS.SmartTextBox txtSeq_809 
            Height          =   315
            Left            =   3270
            TabIndex        =   56
            Top             =   855
            Width           =   480
            _ExtentX        =   847
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin VB.Label Label65 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   525
            TabIndex        =   353
            Top             =   1875
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Label Label66 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   435
            Left            =   120
            TabIndex        =   352
            Top             =   1373
            Visible         =   0   'False
            Width           =   1320
         End
         Begin VB.Label Label42 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Index           =   2
            Left            =   180
            TabIndex        =   351
            Top             =   2160
            Visible         =   0   'False
            Width           =   1290
         End
         Begin VB.Label Label67 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   225
            TabIndex        =   350
            Top             =   2655
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ "
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   90
            TabIndex        =   356
            Top             =   360
            Width           =   1800
         End
         Begin VB.Label Label2 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   225
            Left            =   540
            TabIndex        =   355
            Top             =   900
            Width           =   1380
         End
         Begin VB.Label Label3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   2820
            TabIndex        =   354
            Top             =   885
            Width           =   390
         End
      End
      Begin VB.Label Label48 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   3690
         TabIndex        =   213
         Top             =   4860
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "806-808, 825"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   3
      Left            =   3030
      TabIndex        =   34
      Top             =   630
      Width           =   4965
      Begin VB.Frame Frame4 
         BackColor       =   &H00C0FFFF&
         Height          =   4275
         Left            =   120
         TabIndex        =   35
         Top             =   240
         Width           =   4725
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แบ่งตาม"
            ForeColor       =   &H00FF0000&
            Height          =   960
            Index           =   2
            Left            =   150
            TabIndex        =   36
            Top             =   120
            Width           =   4450
            Begin VB.OptionButton OptType_806 
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสประเภทเครื่องจักรกล"
               Height          =   315
               Index           =   1
               Left            =   2190
               TabIndex        =   38
               Top             =   405
               Width           =   2160
            End
            Begin VB.OptionButton OptType_806 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ศูนย์เครื่องจักรกล"
               Height          =   315
               Index           =   0
               Left            =   435
               TabIndex        =   37
               Top             =   405
               Value           =   -1  'True
               Width           =   2010
            End
         End
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Caption         =   "คณะอนุกรรมการพิจารณา"
            ForeColor       =   &H00FF0000&
            Height          =   960
            Index           =   4
            Left            =   150
            TabIndex        =   39
            Top             =   1080
            Width           =   4450
            Begin VB.OptionButton OptType_806 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ก่อนคณะอนุกรรมการพิจารณา"
               Height          =   495
               Index           =   2
               Left            =   405
               TabIndex        =   40
               Top             =   285
               Value           =   -1  'True
               Width           =   1800
            End
            Begin VB.OptionButton OptType_806 
               BackColor       =   &H00C0FFFF&
               Caption         =   "หลังคณะอนุกรรมการพิจารณา"
               Height          =   345
               Index           =   3
               Left            =   2190
               TabIndex        =   41
               Top             =   360
               Width           =   2130
            End
         End
         Begin VB.CommandButton cmdFindOwner_806 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2205
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   3030
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOwner_806 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2205
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   2655
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type806 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2205
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   3405
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type806 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2205
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   3780
            Width           =   375
         End
         Begin EMS.SmartTextBox txtSeq_806 
            Height          =   315
            Left            =   3060
            TabIndex        =   43
            Top             =   2130
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtEq_Type806 
            Height          =   315
            Index           =   1
            Left            =   1500
            TabIndex        =   50
            Top             =   3795
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtEq_Type806 
            Height          =   315
            Index           =   0
            Left            =   1500
            TabIndex        =   48
            Top             =   3420
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtDescEq_Type806 
            Height          =   315
            Index           =   1
            Left            =   2685
            TabIndex        =   253
            Top             =   3795
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtDescEq_Type806 
            Height          =   315
            Index           =   0
            Left            =   2685
            TabIndex        =   254
            Top             =   3420
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtDescAddressOwner_806 
            Height          =   315
            Index           =   1
            Left            =   2685
            TabIndex        =   255
            Top             =   3030
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtDescAddressOwner_806 
            Height          =   315
            Index           =   0
            Left            =   2685
            TabIndex        =   256
            Top             =   2655
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtYear_806 
            Height          =   315
            Left            =   1500
            TabIndex        =   42
            Top             =   2130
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
         Begin MSMask.MaskEdBox MskAddressOwner_806 
            Height          =   285
            Index           =   0
            Left            =   1500
            TabIndex        =   44
            Top             =   2670
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskAddressOwner_806 
            Height          =   285
            Index           =   1
            Left            =   1500
            TabIndex        =   46
            Top             =   3045
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label16 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   165
            TabIndex        =   262
            Top             =   2160
            Width           =   1320
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   90
            TabIndex        =   261
            Top             =   2610
            Width           =   1320
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   495
            TabIndex        =   260
            Top             =   3060
            Width           =   915
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   150
            TabIndex        =   259
            Top             =   3375
            Width           =   1290
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   195
            TabIndex        =   258
            Top             =   3825
            Width           =   1215
         End
         Begin VB.Label Label17 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   2445
            TabIndex        =   257
            Top             =   2160
            Width           =   840
         End
      End
      Begin VB.Label Label47 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3600
         TabIndex        =   212
         Top             =   4890
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "803-805"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   1
      Left            =   900
      TabIndex        =   19
      Top             =   7170
      Width           =   4965
      Begin VB.Frame Frame13 
         BackColor       =   &H00C0FFFF&
         Height          =   3405
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   4750
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Caption         =   "คณะอนุกรรมการพิจารณา"
            ForeColor       =   &H00FF0000&
            Height          =   975
            Index           =   5
            Left            =   150
            TabIndex        =   21
            Top             =   120
            Width           =   4450
            Begin VB.OptionButton OptType_803 
               BackColor       =   &H00C0FFFF&
               Caption         =   "หลังคณะอนุกรรมการพิจารณา"
               Height          =   345
               Index           =   1
               Left            =   2370
               TabIndex        =   23
               Top             =   360
               Width           =   1800
            End
            Begin VB.OptionButton OptType_803 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ก่อนคณะอนุกรรมการพิจารณา"
               Height          =   495
               Index           =   0
               Left            =   315
               TabIndex        =   22
               Top             =   285
               Value           =   -1  'True
               Width           =   2040
            End
         End
         Begin VB.CommandButton cmdEq_Type803 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2355
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   2760
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type803 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2355
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   2370
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_803 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2355
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   1620
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg_803 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2355
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1995
            Visible         =   0   'False
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqDesc_803 
            Height          =   315
            Index           =   1
            Left            =   2820
            TabIndex        =   325
            TabStop         =   0   'False
            Top             =   2775
            Visible         =   0   'False
            Width           =   1785
            _ExtentX        =   3149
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
         Begin EMS.SmartTextBox txtEqDesc_803 
            Height          =   315
            Index           =   0
            Left            =   2820
            TabIndex        =   326
            TabStop         =   0   'False
            Top             =   2385
            Visible         =   0   'False
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEq_803 
            Height          =   315
            Index           =   1
            Left            =   1650
            TabIndex        =   32
            Top             =   2775
            Visible         =   0   'False
            Width           =   660
            _ExtentX        =   1164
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
         Begin EMS.SmartTextBox txtEq_803 
            Height          =   315
            Index           =   0
            Left            =   1650
            TabIndex        =   30
            Top             =   2385
            Visible         =   0   'False
            Width           =   660
            _ExtentX        =   1164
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
         Begin EMS.SmartTextBox txtOrgDesc_803 
            Height          =   315
            Index           =   1
            Left            =   2820
            TabIndex        =   327
            TabStop         =   0   'False
            Top             =   2010
            Visible         =   0   'False
            Width           =   1785
            _ExtentX        =   3149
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
         Begin EMS.SmartTextBox txtOrgDesc_803 
            Height          =   315
            Index           =   0
            Left            =   2820
            TabIndex        =   328
            TabStop         =   0   'False
            Top             =   1635
            Visible         =   0   'False
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtYear_803 
            Height          =   315
            Left            =   1620
            TabIndex        =   24
            Top             =   1215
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
         Begin EMS.SmartTextBox txtSequnce 
            Height          =   315
            Left            =   3180
            TabIndex        =   25
            Top             =   1215
            Width           =   480
            _ExtentX        =   847
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskOrg_803 
            Height          =   285
            Index           =   0
            Left            =   1650
            TabIndex        =   26
            Top             =   1650
            Visible         =   0   'False
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg_803 
            Height          =   285
            Index           =   1
            Left            =   1650
            TabIndex        =   28
            Top             =   2025
            Visible         =   0   'False
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label63 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Left            =   60
            TabIndex        =   330
            Top             =   1605
            Visible         =   0   'False
            Width           =   1500
         End
         Begin VB.Label Label6 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   225
            Left            =   240
            TabIndex        =   334
            Top             =   1260
            Width           =   1350
         End
         Begin VB.Label Label7 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   2700
            TabIndex        =   333
            Top             =   1245
            Width           =   840
         End
         Begin VB.Label Label62 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   225
            Left            =   345
            TabIndex        =   332
            Top             =   2820
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.Label Label42 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Index           =   1
            Left            =   270
            TabIndex        =   331
            Top             =   2340
            Visible         =   0   'False
            Width           =   1290
         End
         Begin VB.Label Label64 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   645
            TabIndex        =   329
            Top             =   2070
            Visible         =   0   'False
            Width           =   915
         End
      End
      Begin VB.Label Label46 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4 "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3720
         TabIndex        =   211
         Top             =   4800
         Width           =   1200
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "801-802"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Index           =   0
      Left            =   -90
      TabIndex        =   1
      Top             =   7140
      Width           =   4965
      Begin VB.Frame Frame2 
         BackColor       =   &H00C0FFFF&
         Height          =   4530
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   4725
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แบ่งตาม"
            ForeColor       =   &H00FF0000&
            Height          =   960
            Index           =   1
            Left            =   120
            TabIndex        =   3
            Top             =   120
            Width           =   4450
            Begin VB.OptionButton OptType 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ศูนย์เครื่องจักรกล"
               Height          =   315
               Index           =   0
               Left            =   405
               TabIndex        =   4
               Top             =   405
               Value           =   -1  'True
               Width           =   1830
            End
            Begin VB.OptionButton OptType 
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสประเภทเครื่องจักรกล"
               Height          =   315
               Index           =   1
               Left            =   2310
               TabIndex        =   5
               Top             =   405
               Width           =   2070
            End
         End
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Caption         =   "การเสนอ"
            ForeColor       =   &H00FF0000&
            Height          =   960
            Index           =   3
            Left            =   135
            TabIndex        =   6
            Top             =   1230
            Width           =   4450
            Begin VB.OptionButton OptType 
               BackColor       =   &H00C0FFFF&
               Caption         =   "หลังพิจารณาเสนอ"
               Height          =   315
               Index           =   3
               Left            =   2280
               TabIndex        =   8
               Top             =   405
               Width           =   1590
            End
            Begin VB.OptionButton OptType 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ก่อนพิจารณาเสนอ"
               Height          =   315
               Index           =   2
               Left            =   405
               TabIndex        =   7
               Top             =   405
               Value           =   -1  'True
               Width           =   1620
            End
         End
         Begin VB.CommandButton cmdEq_Type 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   2220
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   3945
            Width           =   375
         End
         Begin VB.CommandButton cmdEq_Type 
            Caption         =   "..."
            Height          =   330
            Index           =   0
            Left            =   2220
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   3555
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOwner 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2220
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   2820
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOwner 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2220
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   3195
            Width           =   375
         End
         Begin EMS.SmartTextBox txtTimes_801 
            Height          =   315
            Left            =   2670
            TabIndex        =   10
            Top             =   2430
            Visible         =   0   'False
            Width           =   555
            _ExtentX        =   979
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1515
            TabIndex        =   9
            Top             =   2430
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
         Begin EMS.SmartTextBox txtDescEq_Type 
            Height          =   315
            Index           =   0
            Left            =   2640
            TabIndex        =   234
            Top             =   3570
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtEq_Type 
            Height          =   315
            Index           =   0
            Left            =   1515
            TabIndex        =   15
            Top             =   3570
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtDescEq_Type 
            Height          =   315
            Index           =   1
            Left            =   2640
            TabIndex        =   235
            Top             =   3960
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtEq_Type 
            Height          =   315
            Index           =   1
            Left            =   1515
            TabIndex        =   17
            Top             =   3960
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox MskAddressOwner 
            Height          =   285
            Index           =   0
            Left            =   1515
            TabIndex        =   11
            Top             =   2835
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskAddressOwner 
            Height          =   285
            Index           =   1
            Left            =   1515
            TabIndex        =   13
            Top             =   3210
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAddressOwner 
            Height          =   315
            Index           =   0
            Left            =   2640
            TabIndex        =   236
            Top             =   2820
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtDescAddressOwner 
            Height          =   315
            Index           =   1
            Left            =   2640
            TabIndex        =   237
            Top             =   3195
            Width           =   1950
            _ExtentX        =   3440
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
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   240
            TabIndex        =   243
            Top             =   3990
            Width           =   1215
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
            ForeColor       =   &H00FF0000&
            Height          =   405
            Left            =   165
            TabIndex        =   242
            Top             =   3525
            Width           =   1290
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   540
            TabIndex        =   241
            Top             =   3255
            Width           =   915
         End
         Begin VB.Label Label11 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   135
            TabIndex        =   240
            Top             =   2460
            Width           =   1320
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   375
            Index           =   0
            Left            =   135
            TabIndex        =   239
            Top             =   2820
            Width           =   1320
         End
         Begin VB.Label lblTimes 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            Caption         =   "ครั้งที่"
            Height          =   255
            Left            =   1410
            TabIndex        =   238
            Top             =   2475
            Visible         =   0   'False
            Width           =   1215
         End
      End
      Begin VB.Label Label26 
         BackColor       =   &H00C0FFFF&
         Caption         =   "กระดาษ A4"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   4020
         TabIndex        =   363
         Top             =   4860
         Width           =   855
      End
   End
   Begin VB.Frame fraFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   645
      Left            =   195
      TabIndex        =   365
      Top             =   6435
      Width           =   6105
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1215
         TabIndex        =   367
         TabStop         =   0   'False
         Top             =   180
         Width           =   4065
         _ExtentX        =   7170
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   225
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
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   135
         TabIndex        =   366
         Top             =   225
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   5370
         TabIndex        =   368
         TabStop         =   0   'False
         Top             =   165
         Width           =   375
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายงาน"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6450
      Left            =   180
      TabIndex        =   204
      Top             =   0
      Width           =   11295
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5175
         Left            =   6210
         TabIndex        =   205
         Top             =   1110
         Width           =   4995
         Begin VB.OptionButton Option3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เครื่องจักรเงินทุน"
            Enabled         =   0   'False
            Height          =   315
            Left            =   120
            TabIndex        =   207
            Top             =   360
            Value           =   -1  'True
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.OptionButton Option4 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เครื่องจักรสนับสนุน"
            Enabled         =   0   'False
            Height          =   315
            Left            =   120
            TabIndex        =   206
            Top             =   780
            Visible         =   0   'False
            Width           =   1755
         End
      End
      Begin VB.Frame fraCaption 
         BackColor       =   &H00FFFFFF&
         Height          =   975
         Left            =   6180
         TabIndex        =   209
         Top             =   150
         Width           =   5025
         Begin VB.TextBox txtReportName 
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00DD5500&
            Height          =   735
            Left            =   120
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            TabIndex        =   210
            TabStop         =   0   'False
            Text            =   "frmEMSSR801.frx":3167
            Top             =   180
            Width           =   4785
         End
      End
      Begin MSComctlLib.TreeView TreeReport 
         Height          =   6075
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   10716
         _Version        =   393217
         HideSelection   =   0   'False
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Frame fraPrint 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   645
      Left            =   6300
      TabIndex        =   369
      Top             =   6435
      Width           =   5175
      Begin VB.CommandButton cmdPim 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   90
         TabIndex        =   370
         Top             =   180
         Width           =   1590
      End
      Begin VB.CommandButton cmdEnd 
         Caption         =   "กลับเมนูก่อนหน้า"
         Height          =   375
         Left            =   3720
         TabIndex        =   372
         Top             =   180
         Width           =   1410
      End
      Begin VB.CommandButton CmdPrint 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   375
         Left            =   1920
         TabIndex        =   371
         Top             =   180
         Width           =   1590
      End
   End
End
Attribute VB_Name = "frmEMSSR801"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSR801"
Private Const SCREEN_ID = "EMSSR801"
Private Const TITLE_NAME = "รายงานการจำหน่ายเครื่องจักรกล"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Const CONST_FRA_REPORT_NAME_TOP = 150
Private Const CONST_FRA_REPORT_NAME_LEFT = 6180
Private Const CONST_FRA_REPORT_NAME_WIDTH = 5025
Private Const CONST_FRA_REPORT_NAME_HEIGHT = 975

Private Const CONST_FRA_MAIN_TOP = 0
Private Const CONST_FRA_MAIN_LEFT = 180
Private Const CONST_FRA_MAIN_WIDTH = 11295
Private Const CONST_FRA_MAIN_HEIGHT = 6450

Private Const CONST_TREE_TOP = 240
Private Const CONST_TREE_LEFT = 120
Private Const CONST_TREE_WIDTH = 6015
Private Const CONST_TREE_HEIGHT = 6075

Private Const CONST_FRA_CONDITION_TOP = 1140
Private Const CONST_FRA_CONDITION_LEFT = 6390
Private Const CONST_FRA_CONDITION_WIDTH = 4995
Private Const CONST_FRA_CONDITION_HEIGHT = 5175


Private Const CONST_FRA_FILE_TOP = 6435
Private Const CONST_FRA_FILE_LEFT = 195
Private Const CONST_FRA_FILE_WIDTH = 6105
Private Const CONST_FRA_FILE_HEIGHT = 645

Private Const CONST_FRA_PRINT_TOP = 6435
Private Const CONST_FRA_PRINT_LEFT = 6300
Private Const CONST_FRA_PRINT_WIDTH = 5175
Private Const CONST_FRA_PRINT_HEIGHT = 645

Private mClsReport As clsReport
'Private Const FilterPic = "Text (*.txt)|*.txt"
Private Const SERVICE_OPTION_1 = "1"
Private Const SERVICE_OPTION_2 = "2"
Private COUNT_REP   As Long
Private mOBJECT_CODE As String

Private mTreeSelectedKey As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If chkToFile.value = CHK_TRUE Then
      cmdToFile.enabled = True
      cmdToFile.TabStop = True
      txtToFile.enabled = True
      txtToFile.Text = gAppPathReport & mTreeSelectedKey & ".csv" 'treeReport.SelectedItem.Key & ".txt"
   Else
      cmdToFile.enabled = False
      cmdToFile.TabStop = False
      txtToFile.enabled = False
      txtToFile.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_812_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
mskDate_812 = "__/__/____"
Call ClickCalendar(mskDate_812)
If Not mLock Is Nothing Then mLock.UnlockUI
mskDate_812.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_812_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_817_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
mskDate_817 = "__/__/____"
Call ClickCalendar(mskDate_817)
If Not mLock Is Nothing Then mLock.UnlockUI
mskDate_817.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_817_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_821_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
mskDate_821(Index) = "__/__/____"
Call ClickCalendar(mskDate_821(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
mskDate_821(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_821_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdCalen_822_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
mskDate_823(Index).Text = "__/__/____"
Call ClickCalendar(mskDate_823(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
mskDate_823(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_822_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click()

On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDate)
If Not mLock Is Nothing Then mLock.UnlockUI
mskDate.SetFocus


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


Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEq_Type_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_Type(Index), txtDescEq_Type(Index))
mLock.UnlockUI
If txtEq_Type(Index).enabled Then txtEq_Type(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachineType(txtTypeCode As SmartTextBox, txtDescType As SmartTextBox)
On Error GoTo ErrHandle

Dim frm As frmEMSS814 'ค้นรหัสประเภท
Set frm = New frmEMSS814
frm.gCase = gConstCaseTYPE_MACHINE
frm.gSCREEN_ID = "EMSS814"
frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
Load frm
If frm.gLoadForm Then
   frm.show vbModal
   If frm.gConfirm Then
      txtTypeCode.Text = frm.gEQ_TYPE_CODE
      txtDescType.Text = frm.gEQ_TYPE_NAME
   End If
End If
Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub


Private Sub cmdEq_Type806_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_Type806(Index), txtDescEq_Type806(Index))
mLock.UnlockUI
If txtEq_Type806(Index).enabled Then txtEq_Type806(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type806_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEq_Type812_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_Type812(Index), txtDescEq_Type812(Index))
mLock.UnlockUI
If txtEq_Type812(Index).enabled Then txtEq_Type812(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type812_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEq_Type819_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_819(Index), txtEqDesc_819(Index))
mLock.UnlockUI
If txtEq_819(Index).enabled Then txtEq_819(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type819_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdEq_Type821_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_821(Index), txtEqDesc_821(Index))
mLock.UnlockUI
If txtEq_821(Index).enabled Then txtEq_821(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type821_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdEq_Type823_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpMachineType(txtEq_Type823(Index), txtDescEq_Type823(Index))
   mLock.UnlockUI
   If txtEq_Type823(Index).enabled Then txtEq_Type823(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type823_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindEq_816_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_816(Index), txtEqDesc_816(Index))
mLock.UnlockUI
If txtEq_816(Index).enabled Then txtEq_816(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindEq_816_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub
Private Sub ShowPopUpDocNoJN1(ByVal Index As Integer)
On Error GoTo ErrHandle

Dim sJN_ID As String, sDoc_Date As String
Dim sDOC_NO As String
Dim errcode As Long
Dim FrmPopUp As frmEMSS820

Set FrmPopUp = New frmEMSS820
If Index = 3 Then
    FrmPopUp.gCase = gConstCaseJN1
    FrmPopUp.gService_Type = "JN1"
    FrmPopUp.gblnReport = True
    FrmPopUp.gInputOrgID_Report = Trim$(MskOrgJN1.tag)
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   sDOC_NO = FrmPopUp.gDocNo1
   Unload FrmPopUp
   txtJN1.Text = sDOC_NO
Else
   Unload FrmPopUp
End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNoJN1")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub
Private Sub ShowPopUpDocNo(ByVal Index As Integer)
On Error GoTo ErrHandle

Dim sJN2_ID As String
Dim sDoc_No2 As String
Dim sSP_ID As String
Dim errcode As Long
Dim FrmPopUp As frmEMSS820

Set FrmPopUp = New frmEMSS820
   
If Index = 0 Then
    ' เลขที่ จ.น. 2
   FrmPopUp.gCase = gConstCaseJN2
   FrmPopUp.gblnReport = True
   FrmPopUp.gInputOrgID_Report = Trim$(MskOrgJN2.tag)
   Load FrmPopUp
   
   FrmPopUp.show vbModal
   If FrmPopUp.gConfirm Then
      sDoc_No2 = FrmPopUp.gDocNo2
      Unload FrmPopUp
      txtJN2.Text = sDoc_No2
   Else
      Unload FrmPopUp
   End If
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFindIdJN1_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Index = 3 Then
      If Not Validate_OrgCode(MskOrgJN1, txtDescAddressOwnerJN1, "ศูนย์เครื่องจักรกล", True) Then
         mLock.UnlockUI
         If MskOrgJN1.enabled Then MskOrgJN1.SetFocus
         GoTo BEFORE_EXIT
      End If
      Call ShowPopUpDocNoJN1(Index)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindIdJN1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindIdJN2_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Index = 0 Then
      If Not Validate_OrgCode(MskOrgJN2, txtDescAddressOwnerJN2, "ศูนย์เครื่องจักรกล", True) Then
         mLock.UnlockUI
         If MskOrgJN2.enabled Then MskOrgJN2.SetFocus
         GoTo BEFORE_EXIT
      End If
      Call ShowPopUpDocNo(Index)   ' เลขที่ จน 2
   ElseIf Index = 1 Then
      Call ShowPopUpDocNo(Index) ' เลขที่ จน 1
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindIdJN2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_812_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_812(Index), txtOrgDesc_812(Index))
mLock.UnlockUI
If mskOrg_812(Index).enabled Then mskOrg_812(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_812_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_816_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_816(Index), txtOrgDesc_816(Index))
mLock.UnlockUI
If mskOrg_816(Index).enabled Then mskOrg_816(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_816_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdFindOrg_819_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_819(Index), txtOrgDesc_819(Index))
mLock.UnlockUI
If mskOrg_819(Index).enabled Then mskOrg_819(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_819_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdFindOrg_821_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_821(Index), txtOrgDesc_821(Index))
mLock.UnlockUI
If mskOrg_821(Index).enabled Then mskOrg_821(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_821_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdFindOrg_823_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_823(Index), txtOrgDesc_823(Index))
mLock.UnlockUI
If mskOrg_823(Index).enabled Then txtOrgDesc_823(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_823_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOwner_806_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(MskAddressOwner_806(Index), txtDescAddressOwner_806(Index))
mLock.UnlockUI
If MskAddressOwner_806(Index).enabled Then MskAddressOwner_806(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOwner_806_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOwner_818_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(MskAddressOwner_818(Index), txtDescAddressOwner_818(Index))
mLock.UnlockUI
If MskAddressOwner_818(Index).enabled Then MskAddressOwner_818(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOwner_818_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOwner_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(MskAddressOwner(Index), txtDescAddressOwner(Index))
mLock.UnlockUI
If MskAddressOwner(Index).enabled Then MskAddressOwner(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gAMPHUR_LEVEL = FLAG_N
frm.gCase = gConstCaseE8
frm.gSTATUS = FLAG_Y
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาศูนย์เครื่องจักรกล"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   txtDesc.Text = frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub


Private Sub cmdFindOwnerJN1_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call ShowPopUpOrg_Addresss(MskOrgJN1, txtDescAddressOwnerJN1)
   mLock.UnlockUI
   If MskOrgJN1.enabled Then MskOrgJN1.SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOwnerJN1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdFindOwnerJN2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call ShowPopUpOrg_Addresss(MskOrgJN2, txtDescAddressOwnerJN2)
   mLock.UnlockUI
   If MskOrgJN2.enabled Then MskOrgJN2.SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOwnerJN2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineF802_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
      Call ShowPopUpMachine
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineF802_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachine()
On Error GoTo ErrHandle
Dim frm As frmEMSS821
Dim sMachine As String
Set frm = New frmEMSS821
frm.gCase = gconstCaseQUERY
Load frm
frm.show vbModal
If frm.gConfirm Then
   sMachine = frm.gDOH_NO
   Unload frm
   mLock.UnlockUI
   MskMachineF802.Text = sMachine
   If MskMachineF802.enabled Then MskMachineF802.SetFocus
Else
   Unload frm
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachine", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPim_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim errcode As Long

   If Not Validate_Data Then GoTo BEFORE_EXIT
   If Not AddParameter Then GoTo BEFORE_EXIT
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'############# Print Preview ################
   Set frmPrintDialog.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
   mLock.UnlockUI
   frmPrintDialog.show vbModal

BEFORE_EXIT:
   
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPim_Click")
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
Dim errcode As Long

   If Not Validate_Data Then GoTo BEFORE_EXIT
   If Not AddParameter Then GoTo BEFORE_EXIT
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function AddParameter() As Boolean
On Error GoTo ErrHandle
Dim sDateTime As String
Dim sTemp As String
Dim productType As String
AddParameter = False
sDateTime = GetServerUserDate(True)

'   Select Case TreeReport.SelectedItem.Key
   Select Case mTreeSelectedKey
      Case "EMSR801", "EMSR802"
                  
         If mTreeSelectedKey = "EMSR801" Then
            Set mClsReport = New ClsRptEMSR801
         Else
            Set mClsReport = New ClsRptEMSR802
         End If
                  
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear.Text), "BUDGET_YEAR")
         
         If OptType(2).value And OptType(0).value Then
         
            Call mClsReport.AddParam("TYPE_ORG", "TYPE")
            Call mClsReport.AddParam("1", "SERVICE_OPTION")
            
         ElseIf OptType(2).value And OptType(1).value Then
         
            Call mClsReport.AddParam("TYPE_EQ_TYPE_CODE", "TYPE")
            Call mClsReport.AddParam("2", "SERVICE_OPTION")
            
         ElseIf OptType(3).value And OptType(0).value Then
         
            Call mClsReport.AddParam("TYPE_ORG", "TYPE")
            Call mClsReport.AddParam("3", "SERVICE_OPTION")
            Call mClsReport.AddParam(Trim$(txtTimes_801.Text), "TIMES_NO")
            
         ElseIf OptType(3).value And OptType(1).value Then
         
            Call mClsReport.AddParam("TYPE_EQ_TYPE_CODE", "TYPE")
            Call mClsReport.AddParam("4", "SERVICE_OPTION")
            Call mClsReport.AddParam(Trim$(txtTimes_801.Text), "TIMES_NO")
            
         End If
         
         If Trim$(MskAddressOwner(0).Text) <> gConstOrgAddressFormat And Trim$(MskAddressOwner(1).Text) = gConstOrgAddressFormat Then
            MskAddressOwner(1).Text = MskAddressOwner(0).Text
         End If
         
         If Trim$(MskAddressOwner(0).Text) <> gConstOrgAddressFormat And _
            Trim$(MskAddressOwner(1).Text) <> gConstOrgAddressFormat Then
            Call mClsReport.AddParam(Trim$(MskAddressOwner(0).tag), "ORG_ID_FROM")
            Call mClsReport.AddParam(Trim$(MskAddressOwner(1).tag), "ORG_ID_TO")
            Call mClsReport.AddParam(Trim$(MskAddressOwner(0).Text), "ORG_CODE_FROM")
            Call mClsReport.AddParam(Trim$(MskAddressOwner(1).Text), "ORG_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtDescAddressOwner(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtDescAddressOwner(1).Text), "ORG_NAME_TO")
         Else
            Call mClsReport.AddParam("", "ORG_ID_FROM")
            Call mClsReport.AddParam("", "ORG_ID_TO")
            Call mClsReport.AddParam("", "ORG_CODE_FROM")
            Call mClsReport.AddParam("", "ORG_CODE_TO")
            Call mClsReport.AddParam("", "ORG_NAME_FROM")
            Call mClsReport.AddParam("", "ORG_NAME_TO")
         End If
      
        If Trim$(txtEq_Type(0).Text) <> "" And _
           Trim$(txtEq_Type(1).Text) <> "" Then
            Call mClsReport.AddParam(Trim$(txtEq_Type(0).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_Type(1).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtDescEq_Type(0).Text), "EQ_TYPE_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtDescEq_Type(1).Text), "EQ_TYPE_NAME_TO")
       Else
            Call mClsReport.AddParam("", "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam("", "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam("", "EQ_TYPE_NAME_FROM")
            Call mClsReport.AddParam("", "EQ_TYPE_NAME_TO")
       End If
           
       
           
      Case "EMSR803", "EMSR804", "EMSR805"
      
         If mTreeSelectedKey = "EMSR803" Then
            Set mClsReport = New ClsRptEMSR803
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(DISPOSAL_TYPE_NO_EXCEED, "DISPOSAL_TYPE")
            
         ElseIf mTreeSelectedKey = "EMSR804" Then
          Set mClsReport = New ClsRptEMSR804
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(DISPOSAL_TYPE_EXCEED, "DISPOSAL_TYPE")
            
         ElseIf mTreeSelectedKey = "EMSR805" Then
            Set mClsReport = New ClsRptEMSR805
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(DISPOSAL_TYPE_HOLD, "DISPOSAL_TYPE")
         End If
            Call mClsReport.AddParam(Trim$(txtYear_803.Text), "BUDGET_YEAR")
            Call mClsReport.AddParam(Trim$(txtSequnce.Text), "TIMES_NO")
            If OptType_803(0).value Then
               Call mClsReport.AddParam(gConstOPINOIN_BEFORCE, "OPINION")
            Else
               Call mClsReport.AddParam(gConstOPINOIN_AFTER, "OPINION")
            End If
            
    '--------
    Case "EMSR806", "EMSR807", "EMSR808", "EMSR825"
                  
         
         If mTreeSelectedKey = "EMSR806" Then
            Set mClsReport = New ClsRptEMSR806
            Call mClsReport.AddParam(DISPOSAL_TYPE_NO_EXCEED, "DISPOSAL_TYPE")
         ElseIf mTreeSelectedKey = "EMSR807" Then
            Set mClsReport = New ClsRptEMSR806
            Call mClsReport.AddParam(DISPOSAL_TYPE_EXCEED, "DISPOSAL_TYPE")
         ElseIf mTreeSelectedKey = "EMSR808" Then
            Set mClsReport = New ClsRptEMSR806
            Call mClsReport.AddParam(DISPOSAL_TYPE_HOLD, "DISPOSAL_TYPE")
         ElseIf mTreeSelectedKey = "EMSR825" Then
               Set mClsReport = New ClsRptEMSR825
         End If
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtSeq_806.Text), "TIMES_NO")
         Call mClsReport.AddParam(Trim$(txtYear_806.Text), "BUDGET_YEAR")
   
         Call mClsReport.AddParam(Trim$(MskAddressOwner_806(0).tag), "ORG_ID_FROM")
         Call mClsReport.AddParam(Trim$(MskAddressOwner_806(1).tag), "ORG_ID_TO")
         Call mClsReport.AddParam(Trim$(MskAddressOwner_806(0).Text), "ORG_CODE_FROM")
         Call mClsReport.AddParam(Trim$(MskAddressOwner_806(1).Text), "ORG_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtDescAddressOwner_806(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtDescAddressOwner_806(1).Text), "ORG_NAME_TO")
         
         Call mClsReport.AddParam(Trim$(txtEq_Type806(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEq_Type806(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type806(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type806(1).Text), "EQ_TYPE_NAME_TO")
         
         
         If OptType_806(0).value Then
            Call mClsReport.AddParam("TYPE_ORG", "TYPE")
            Call mClsReport.AddParam("1", "ORDER_FLAG")
         ElseIf OptType_806(1).value Then
            Call mClsReport.AddParam("TYPE_EQ_TYPE_CODE", "TYPE")
            Call mClsReport.AddParam("2", "ORDER_FLAG")
         End If
         
         If OptType_806(2).value Then
            Call mClsReport.AddParam(gConstOPINOIN_BEFORCE, "OPINION")
            Call mClsReport.AddParam("1", "FLAG_BEF_AFT")
         Else
            Call mClsReport.AddParam(gConstOPINOIN_AFTER, "OPINION")
            Call mClsReport.AddParam("2", "FLAG_BEF_AFT")
         End If
         
      Case "EMSR809", "EMSR810", "EMSR811"
      
          If mTreeSelectedKey = "EMSR809" Then
            Set mClsReport = New ClsRptEMSR809
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(DISPOSAL_TYPE_NO_EXCEED, "DISPOSAL_TYPE")
            
            
         ElseIf mTreeSelectedKey = "EMSR810" Then
            Set mClsReport = New ClsRptEMSR810
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(DISPOSAL_TYPE_EXCEED, "DISPOSAL_TYPE")
            
         ElseIf mTreeSelectedKey = "EMSR811" Then
         Set mClsReport = New ClsRptEMSR811
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(DISPOSAL_TYPE_HOLD, "DISPOSAL_TYPE")
            
         End If
         Call mClsReport.AddParam(Trim$(txtYear_809.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtSeq_809.Text), "TIMES_NO")
         Call mClsReport.AddParam(Trim$(mskDate.Text), "APPROVE_DATE")
            
      Case "EMSR812", "EMSR813", "EMSR814"

         If mTreeSelectedKey = "EMSR812" Then
            Set mClsReport = New ClsRptEMSR812
            Call mClsReport.AddParam(DISPOSAL_TYPE_NO_EXCEED, "DISPOSAL_TYPE")
         
         ElseIf mTreeSelectedKey = "EMSR813" Then
            Set mClsReport = New ClsRptEMSR813
            Call mClsReport.AddParam(DISPOSAL_TYPE_EXCEED, "DISPOSAL_TYPE")
            
         ElseIf mTreeSelectedKey = "EMSR814" Then
            Set mClsReport = New ClsRptEMSR814
            Call mClsReport.AddParam(DISPOSAL_TYPE_HOLD, "DISPOSAL_TYPE")
         End If
            
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtSeq_812.Text), "TIMES_NO")
         Call mClsReport.AddParam(Trim$(txtYear_812.Text), "BUDGET_YEAR")
         
         Call mClsReport.AddParam(Trim$(txtEq_Type812(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEq_Type812(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type812(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type812(1).Text), "EQ_TYPE_NAME_TO")
         Call mClsReport.AddParam(Trim$(mskDate_812.Text), "APPROVE_DATE")
         
         If Trim$(mskOrg_812(0).Text) <> gConstOrgAddressFormat And Trim$(mskOrg_812(1).Text) = gConstOrgAddressFormat Then
            mskOrg_812(1).Text = mskOrg_812(0).Text
         End If
         'Org
         If Trim$(mskOrg_812(0).Text) <> gConstOrgAddressFormat And _
            Trim$(mskOrg_812(1).Text) <> gConstOrgAddressFormat Then
            Call mClsReport.AddParam(Trim$(mskOrg_812(0).tag), "ORG_ID_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_812(1).tag), "ORG_ID_TO")
            Call mClsReport.AddParam(Trim$(mskOrg_812(0).Text), "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_812(1).Text), "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_812(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_812(1).Text), "ORG_NAME_TO")
         Else
            Call mClsReport.AddParam("", "ORG_ID_FROM")
            Call mClsReport.AddParam("", "ORG_ID_TO")
            Call mClsReport.AddParam("", "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam("", "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam("", "ORG_NAME_FROM")
            Call mClsReport.AddParam("", "ORG_NAME_TO")
         End If
         
      Case "EMSR815"
         
            Set mClsReport = New ClsRptEMSR815
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(txtYear_815.Text), "BUDGET_YEAR")
            
         If Trim$(mskOrg_812(2).Text) <> gConstOrgAddressFormat And Trim$(mskOrg_812(3).Text) = gConstOrgAddressFormat Then
            mskOrg_812(3).Text = mskOrg_812(2).Text
         End If
         'Org
         If Trim$(mskOrg_812(2).Text) <> gConstOrgAddressFormat And _
            Trim$(mskOrg_812(3).Text) <> gConstOrgAddressFormat Then
            Call mClsReport.AddParam(Trim$(mskOrg_812(3).tag), "ORG_ID_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_812(2).tag), "ORG_ID_TO")
            Call mClsReport.AddParam(Trim$(mskOrg_812(3).Text), "ORG_CODE_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_812(2).Text), "ORG_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_812(3).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_812(2).Text), "ORG_NAME_TO")
         Else
            Call mClsReport.AddParam("", "ORG_ID_FROM")
            Call mClsReport.AddParam("", "ORG_ID_TO")
            Call mClsReport.AddParam("", "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam("", "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam("", "ORG_NAME_FROM")
            Call mClsReport.AddParam("", "ORG_NAME_TO")
         End If
            
      Case "EMSR816"
               
            Set mClsReport = New ClsRptEMSR816
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(SERVICE_OPTION_1), "SERVICE_OPTION")
            Call mClsReport.AddParam(Trim$(txtYear_816.Text), "BUDGET_YEAR")
            Call mClsReport.AddParam(Trim$(txtSeq_816.Text), "TIMES_NO")
            Call mClsReport.AddParam(Trim$(txtEq_816(0).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_816(0).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_816(1).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_816(1).Text), "EQ_NAME_TO")
            Call mClsReport.AddParam(Trim$(mskOrg_816(0).Text), "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_816(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_816(1).Text), "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_816(1).Text), "ORG_NAME_TO")
            
            Call mClsReport.AddParam(Trim$(cboDisType.listindex), "DISPOSAL_TYPE")
            
      Case "EMSR817"
               
            Set mClsReport = New ClsRptEMSR817
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$("SERVICE_OPTION_1"), "SERVICE_OPTION")
            
            Call mClsReport.AddParam(Trim$(mskDate_817.Text), "APPROVE_DATE")
            Call mClsReport.AddParam(Trim$(txtYear_816.Text), "BUDGET_YEAR")
            Call mClsReport.AddParam(Trim$(txtSeq_816.Text), "TIMES_NO")
            Call mClsReport.AddParam(Trim$(txtEq_816(0).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_816(0).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_816(1).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_816(1).Text), "EQ_NAME_TO")
            Call mClsReport.AddParam(Trim$(mskOrg_816(0).Text), "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_816(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_816(1).Text), "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_816(1).Text), "ORG_NAME_TO")
            
            Call mClsReport.AddParam(Trim$(cboDisType.listindex), "DISPOSAL_TYPE")
            
      Case "EMSR818"
            Set mClsReport = New ClsRptEMSR818
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(txtYear_818.Text), "BUDGET_YEAR")
            Call mClsReport.AddParam(Trim$(MskAddressOwner_818(0).Text), "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam(Trim$(MskAddressOwner_818(1).Text), "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam(Trim$(txtDescAddressOwner_818(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtDescAddressOwner_818(1).Text), "ORG_NAME_TO")
            
      Case "EMSR819"
      
            Set mClsReport = New ClsRptEMSR819
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(txtyear_819.Text, "BUDGET_YEAR")
            Call mClsReport.AddParam(txtSeq_819.Text, "TIMES_NO")
            Call mClsReport.AddParam(Trim$(mskOrg_819(0).Text), "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_819(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_819(1).Text), "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_819(1).Text), "ORG_NAME_TO")
            Call mClsReport.AddParam(Trim$(txtEq_819(0).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(0).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_819(1).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(1).Text), "EQ_NAME_TO")
            If OptType_819(0).value Then
               Call mClsReport.AddParam("TYPE_ORG", "TYPE")
            Else
               Call mClsReport.AddParam("TYPE_EQ_TYPE_CODE", "TYPE")
            End If
            If optFlag(0).value Then
               Call mClsReport.AddParam(FLAG_N, "FLAG_CONFIRM_DISPOSAL")
            ElseIf optFlag(1).value Then
               Call mClsReport.AddParam(FLAG_Y, "FLAG_CONFIRM_DISPOSAL")
            Else
               Call mClsReport.AddParam("A", "FLAG_CONFIRM_DISPOSAL")
            End If
            
      Case "EMSR820"
      
            Set mClsReport = New ClsRptEMSR820
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            
            Call mClsReport.AddParam(txtyear_819.Text, "BUDGET_YEAR")
            Call mClsReport.AddParam(txtSeq_819.Text, "TIMES_NO")
            Call mClsReport.AddParam(Trim$(mskOrg_819(0).Text), "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_819(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_819(1).Text), "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_819(1).Text), "ORG_NAME_TO")
            Call mClsReport.AddParam(Trim$(txtEq_819(0).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(0).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_819(1).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(1).Text), "EQ_NAME_TO")
            If optFlag(0).value Then
               Call mClsReport.AddParam(FLAG_N, "FLAG_CONFIRM_DISPOSAL")
            ElseIf optFlag(1).value Then
               Call mClsReport.AddParam(FLAG_Y, "FLAG_CONFIRM_DISPOSAL")
            Else
               Call mClsReport.AddParam("A", "FLAG_CONFIRM_DISPOSAL")
            End If
      
      Case "EMSR821"
      
            Set mClsReport = New ClsRptEMSR821
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            
            Call mClsReport.AddParam(Trim$(mskDate_821(0).Text), "DISPOSAL_DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate_821(1).Text), "DISPOSAL_DATE_TO")
            
            Call mClsReport.AddParam(Trim$(txtEq_821(0).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_821(0).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_821(1).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_821(1).Text), "EQ_NAME_TO")
            Call mClsReport.AddParam(Trim$(mskOrg_821(0).Text), "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_821(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_821(1).Text), "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_821(1).Text), "ORG_NAME_TO")
   
     Case "EMSR822"
   
            Set mClsReport = New ClsRptEMSR822
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            
            Call mClsReport.AddParam(Trim$(mskDate_821(0).Text), "DISPOSAL_DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate_821(1).Text), "DISPOSAL_DATE_TO")
            Call mClsReport.AddParam(Trim$(txtEq_821(0).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_821(0).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_821(1).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_821(1).Text), "EQ_NAME_TO")
            Call mClsReport.AddParam(Trim$(mskOrg_821(0).Text), "ORG_CODE_SCODE_FROM")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_821(0).Text), "ORG_NAME_FROM")
            Call mClsReport.AddParam(Trim$(mskOrg_821(1).Text), "ORG_CODE_SCODE_TO")
            Call mClsReport.AddParam(Trim$(txtOrgDesc_821(1).Text), "ORG_NAME_TO")
            
      Case "EMSR823", "EMSR824"
            If mTreeSelectedKey = "EMSR823" Then
               Set mClsReport = New ClsRptEMSR823
            Else
               Set mClsReport = New ClsRptEMSR824
            End If
            'Set mClsReport = New ClsRptEMSR823
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(txtYear_823.Text), "BUDGET_YEAR")
            Call mClsReport.AddParam(Trim$(mskDate_823(0).Text), "DISPOSAL_DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate_823(1).Text), "DISPOSAL_DATE_TO")
            
            'Eq
            Call mClsReport.AddParam(Trim$(txtEq_Type823(0).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_Type823(1).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtDescEq_Type823(0).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtDescEq_Type823(1).Text), "EQ_NAME_TO")
                     
            If Trim$(mskOrg_823(0).Text) <> gConstOrgAddressFormat And Trim$(mskOrg_823(1).Text) = gConstOrgAddressFormat Then
               mskOrg_823(1).Text = mskOrg_823(0).Text
            End If
            'Org
            If Trim$(mskOrg_823(0).Text) <> gConstOrgAddressFormat And _
               Trim$(mskOrg_823(1).Text) <> gConstOrgAddressFormat Then
               Call mClsReport.AddParam(Trim$(mskOrg_823(0).tag), "ORG_ID_FROM")
               Call mClsReport.AddParam(Trim$(mskOrg_823(1).tag), "ORG_ID_TO")
               Call mClsReport.AddParam(mskOrg_823(0).Text, "ORG_CODE_SCODE_FROM")
               Call mClsReport.AddParam(mskOrg_823(1).Text, "ORG_CODE_SCODE_TO")
               Call mClsReport.AddParam(Trim$(txtOrgDesc_823(0).Text), "ORG_NAME_FROM")
               Call mClsReport.AddParam(Trim$(txtOrgDesc_823(1).Text), "ORG_NAME_TO")
            Else
               Call mClsReport.AddParam("", "ORG_ID_FROM")
               Call mClsReport.AddParam("", "ORG_ID_TO")
               Call mClsReport.AddParam("", "ORG_CODE_SCODE_FROM")
               Call mClsReport.AddParam("", "ORG_CODE_SCODE_TO")
               Call mClsReport.AddParam("", "ORG_NAME_FROM")
               Call mClsReport.AddParam("", "ORG_NAME_TO")
            End If
            
      Case "EMSR827", "EMSR828", "EMSR829"
           
            If mTreeSelectedKey = "EMSR827" Then
               Set mClsReport = New ClsRptEMSR827
            ElseIf mTreeSelectedKey = "EMSR828" Then
               Set mClsReport = New ClsRptEMSR828
            ElseIf mTreeSelectedKey = "EMSR829" Then
               Set mClsReport = New ClsRptEMSR829
            Else
               GoTo BEFORE_EXIT
            End If
            
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(txtBudgetYear.Text), "BUDGET_YEAR")

            Call mClsReport.AddParam(Trim$(txtTimeNo.Text), "TIMES_NO")
            'Eq
            Call mClsReport.AddParam(Trim$(txtEq_819(5).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_819(4).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(5).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(4).Text), "EQ_NAME_TO")
            
            If OptType_825(1).value Then
               Call mClsReport.AddParam("1", "ORDER_FLAG")
               Call mClsReport.AddParam(OptType_825(1).Caption, "ORDER_CAPTION")
            Else
               Call mClsReport.AddParam("2", "ORDER_FLAG")
               Call mClsReport.AddParam(OptType_825(2).Caption, "ORDER_CAPTION")
            End If
            'Org
            
            If Trim$(mskOrg_819(4).Text) <> gConstOrgAddressFormat And Trim$(mskOrg_819(5).Text) = gConstOrgAddressFormat Then
               mskOrg_819(5).Text = mskOrg_819(4).Text
            End If
            If Trim$(mskOrg_819(4).Text) <> gConstOrgAddressFormat And _
               Trim$(mskOrg_819(5).Text) <> gConstOrgAddressFormat Then
               Call mClsReport.AddParam(Trim$(mskOrg_819(4).tag), "ORG_ID_FROM")
               Call mClsReport.AddParam(Trim$(mskOrg_819(5).tag), "ORG_ID_TO")
               Call mClsReport.AddParam(mskOrg_819(4).Text, "ORG_CODE_SCODE_FROM")
               Call mClsReport.AddParam(mskOrg_819(5).Text, "ORG_CODE_SCODE_TO")
               Call mClsReport.AddParam(Trim$(txtOrgDesc_819(4).Text), "ORG_NAME_FROM")
               Call mClsReport.AddParam(Trim$(txtOrgDesc_819(5).Text), "ORG_NAME_TO")
            Else
               Call mClsReport.AddParam("", "ORG_ID_FROM")
               Call mClsReport.AddParam("", "ORG_ID_TO")
               Call mClsReport.AddParam("", "ORG_CODE_SCODE_FROM")
               Call mClsReport.AddParam("", "ORG_CODE_SCODE_TO")
               Call mClsReport.AddParam("", "ORG_NAME_FROM")
               Call mClsReport.AddParam("", "ORG_NAME_TO")
            End If
            
         Case "EMSR826"
           
            Set mClsReport = New ClsRptEMSR826
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(txtBudgetYear826.Text), "BUDGET_YEAR")
            
            If optDailyYear.value Then
               Call mClsReport.AddParam("Y", "FLAG_YEARLY")
            Else
               Call mClsReport.AddParam("N", "FLAG_YEARLY")
            End If
            'Eq
            Call mClsReport.AddParam(Trim$(txtEq_819(2).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_819(3).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(2).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(3).Text), "EQ_NAME_TO")
            
            If Trim$(mskOrg_819(3).Text) <> gConstOrgAddressFormat And Trim$(mskOrg_819(2).Text) = gConstOrgAddressFormat Then
               mskOrg_819(2).Text = mskOrg_819(3).Text
            End If
            'Org
             If Trim$(mskOrg_819(3).Text) <> gConstOrgAddressFormat And _
               Trim$(mskOrg_819(2).Text) <> gConstOrgAddressFormat Then
               Call mClsReport.AddParam(Trim$(mskOrg_819(3).tag), "ORG_ID_FROM")
               Call mClsReport.AddParam(Trim$(mskOrg_819(2).tag), "ORG_ID_TO")
               Call mClsReport.AddParam(mskOrg_819(3).Text, "ORG_CODE_SCODE_FROM")
               Call mClsReport.AddParam(mskOrg_819(2).Text, "ORG_CODE_SCODE_TO")
               Call mClsReport.AddParam(Trim$(txtOrgDesc_819(3).Text), "ORG_NAME_FROM")
               Call mClsReport.AddParam(Trim$(txtOrgDesc_819(2).Text), "ORG_NAME_TO")
            Else
               Call mClsReport.AddParam("", "ORG_ID_FROM")
               Call mClsReport.AddParam("", "ORG_ID_TO")
               Call mClsReport.AddParam("", "ORG_CODE_SCODE_FROM")
               Call mClsReport.AddParam("", "ORG_CODE_SCODE_TO")
               Call mClsReport.AddParam("", "ORG_NAME_FROM")
               Call mClsReport.AddParam("", "ORG_NAME_TO")
            End If
            
      Case "EMSR830"
            Set mClsReport = New ClsRptEMSR830
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(txtBudgetYear830.Text), "BUDGET_YEAR")
            Call mClsReport.AddParam(Trim$(txtTimeNo830.Text), "TIMES_NO")
            'Eq
            Call mClsReport.AddParam(Trim$(txtEq_819(7).Text), "EQ_TYPE_CODE_FROM")
            Call mClsReport.AddParam(Trim$(txtEq_819(6).Text), "EQ_TYPE_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(7).Text), "EQ_NAME_FROM")
            Call mClsReport.AddParam(Trim$(txtEqDesc_819(6).Text), "EQ_NAME_TO")
            
      Case "EMSF801"
      
            Set mClsReport = New ClsRptEMSF801
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(MskOrgJN1.tag), "ORG_ID")
            Call mClsReport.AddParam(Trim$(MskOrgJN1.Text), "ORG_CODE")
            Call mClsReport.AddParam(Trim$(txtDescAddressOwnerJN1.Text), "ORG_NAME")
            Call mClsReport.AddParam(Trim$(txtJN1.Text), "DOC_NO")
            
      Case "EMSF802"
      
            Set mClsReport = New ClsRptEMSF802
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(MskOrgJN2.tag), "ORG_ID")
            Call mClsReport.AddParam("E", "SERVICE_OPTION")
            Call mClsReport.AddParam(Trim$(MskOrgJN2.Text), "ORG_CODE")
            Call mClsReport.AddParam(Trim$(txtDescAddressOwnerJN2.Text), "ORG_NAME")
            Call mClsReport.AddParam(Trim$(txtJN2.Text), "JN2_ID_DOC_NO")
            Call mClsReport.AddParam(Trim$(txtJN2.Text), "JN2_DOC_NO")
            Call mClsReport.AddParam(Replace$(Replace$(MskMachineF802.Text, "_", ""), "-", ""), "DOH_NO")
            
     Case "EMSRD01"
            productType = IIf(cboProductType(0).listindex = 0, PRODUCT_TYPE_OFFICE, PRODUCT_TYPE_SURVEY)
            Set mClsReport = New ClsRptEMSRD01
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(txtYear_818.Text), "BUDGET_YEAR")
            Call mClsReport.AddParam(Trim$(MskAddressOwner_818(0).Text), "ORG_CODE_FR")
            Call mClsReport.AddParam(Trim$(MskAddressOwner_818(1).Text), "ORG_CODE_TO")
            Call mClsReport.AddParam(Trim$(txtDescAddressOwner_818(0).Text), "ORG_NAME_FR")
            Call mClsReport.AddParam(Trim$(txtDescAddressOwner_818(1).Text), "ORG_NAME_TO")
            Call mClsReport.AddParam(productType, "PRODUCT_TYPE")

   
   Case "EMSRD02"
            productType = IIf(cboProductType(1).listindex = 0, PRODUCT_TYPE_OFFICE, PRODUCT_TYPE_SURVEY)
            Set mClsReport = New ClsRptEMSRD02
            Call mClsReport.AddParam(sDateTime, "DATETIME")
            Call mClsReport.AddParam(Trim$(txtYear_823.Text), "BUDGET_YEAR")
            Call mClsReport.AddParam(Trim$(mskDate_823(0).Text), "DISPOSAL_DATE_FR")
            Call mClsReport.AddParam(Trim$(mskDate_823(1).Text), "DISPOSAL_DATE_TO")
            Call mClsReport.AddParam(productType, "PRODUCT_TYPE")
                     
            If Trim$(mskOrg_823(0).Text) <> gConstOrgAddressFormat And Trim$(mskOrg_823(1).Text) = gConstOrgAddressFormat Then
               mskOrg_823(1).Text = mskOrg_823(0).Text
            End If
            'Org
            If Trim$(mskOrg_823(0).Text) <> gConstOrgAddressFormat And _
               Trim$(mskOrg_823(1).Text) <> gConstOrgAddressFormat Then
               Call mClsReport.AddParam(mskOrg_823(0).Text, "ORG_CODE_FR")
               Call mClsReport.AddParam(mskOrg_823(1).Text, "ORG_CODE_TO")
               Call mClsReport.AddParam(Trim$(txtOrgDesc_823(0).Text), "ORG_NAME_FR")
               Call mClsReport.AddParam(Trim$(txtOrgDesc_823(1).Text), "ORG_NAME_TO")
            Else
               Call mClsReport.AddParam("", "ORG_CODE_FR")
               Call mClsReport.AddParam("", "ORG_CODE_TO")
               Call mClsReport.AddParam("", "ORG_NAME_FR")
               Call mClsReport.AddParam("", "ORG_NAME_TO")
            End If
      
            
    Case Else
              GoTo BEFORE_EXIT
   End Select

 AddParameter = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddParameter")
   Err.Raise gErrhandler.LastErrNo, "AddParameter", gErrhandler.LastErrMsg
End Function


Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle

Validate_Data = False

'   Select Case TreeReport.SelectedItem.Key
   Select Case mTreeSelectedKey
      Case "EMSR801", "EMSR802"
            If Not Validate_EMS801_802 Then GoTo BEFORE_EXIT
      Case "EMSR803", "EMSR804", "EMSR805"
            If Not Validate_EMS803_804_805 Then GoTo BEFORE_EXIT
      Case "EMSR806", "EMSR807", "EMSR808"
            If Not Validate_EMS806_807_808 Then GoTo BEFORE_EXIT
      Case "EMSR809", "EMSR810", "EMSR811"
            If Not Validate_EMS809_810_811 Then GoTo BEFORE_EXIT
      Case "EMSR812", "EMSR813", "EMSR814"
            If Not Validate_EMS812_813_814 Then GoTo BEFORE_EXIT
      Case "EMSR815"
            If Not Validate_EMS815 Then GoTo BEFORE_EXIT
      Case "EMSR816", "EMSR817"
            If Not Validate_EMS816_817 Then GoTo BEFORE_EXIT
      Case "EMSR818", "EMSRD01"
            If Not Validate_EMS818_D01 Then GoTo BEFORE_EXIT
      Case "EMSR819", "EMSR820"
            If Not Validate_EMS819_820 Then GoTo BEFORE_EXIT
      Case "EMSR821", "EMSR822"
            If Not Validate_EMS821_822 Then GoTo BEFORE_EXIT
      Case "EMSR825"
'            If Not Validate_EMS825 Then GoTo BEFORE_EXIT
            If Not Validate_EMS806_807_808 Then GoTo BEFORE_EXIT
      Case "EMSR827", "EMSR828", "EMSR829"
            If Not Validate_EMS827 Then GoTo BEFORE_EXIT
      Case "EMSR826"
            If Not Validate_EMS826 Then GoTo BEFORE_EXIT
      Case "EMSR830"
            If Not Validate_EMS830 Then GoTo BEFORE_EXIT
      Case "EMSF801"
            If Not Validate_EMSF801 Then GoTo BEFORE_EXIT
      Case "EMSF802"
            If Not Validate_EMSF802 Then GoTo BEFORE_EXIT
            
      Case "EMSR823", "EMSR824", "EMSRD02"
            If Not Validate_EMS823_824_D02 Then GoTo BEFORE_EXIT
      
      Case Else
         Call GetResMsg(0, "กรุณาเลือกรายงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
         Validate_Data = False
   End Select

If chkToFile.value Then
   If Trim$(txtToFile.Text) = "" Then
     Call MsgBox("กรุณาเลือกหรือสร้างชื่อ File ที่จะบันทึก", vbExclamation, MSG_TITLE_EXCLAMATION)
     If cmdToFile.enabled Then cmdToFile.SetFocus
     GoTo BEFORE_EXIT
   End If
   If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
End If

Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS819_820() As Boolean
On Error GoTo ErrHandle

Dim sMsgCaption

   Validate_EMS819_820 = False

'************************************ year ************************************
      If Not Validate_Year(txtyear_819, True) Then
         mLock.UnlockUI
         If txtyear_819.enabled Then txtyear_819.SetFocus
         GoTo BEFORE_EXIT
      End If
'************************************* time no *********************************
         If Not Validate_Times_No(txtSeq_819, False) Then
            mLock.UnlockUI
            If txtSeq_819.enabled Then txtSeq_819.SetFocus
            GoTo BEFORE_EXIT
         End If
'*************************************ศูนย์เครื่องจักรกล******************************************
      If Trim$(mskOrg_819(0).Text) <> gConstOrgFormat Or Trim$(mskOrg_819(1).Text) <> gConstOrgFormat Then
         
         If Trim$(mskOrg_819(0).Text) <> gConstOrgFormat Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_819(0), txtOrgDesc_819(0), "รหัสศูนย์เครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If mskOrg_819(0).enabled Then mskOrg_819(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(mskOrg_819(1).Text) <> gConstOrgFormat Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_819(1), txtOrgDesc_819(1), "รหัสศูนย์เครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If mskOrg_819(1).enabled Then mskOrg_819(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(mskOrg_819(0).Text) <> gConstOrgFormat And Trim$(mskOrg_819(1).Text) = gConstOrgFormat Then
            mskOrg_819(1).Text = mskOrg_819(0).Text
            txtOrgDesc_819(1).Text = txtOrgDesc_819(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(mskOrg_819(0).Text) = gConstOrgFormat And Trim$(mskOrg_819(1).Text) <> gConstOrgFormat Then
            Call GetResMsg(0, "กรุณากรอกรหัสศูนย์เครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_819(0).enabled Then mskOrg_819(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(mskOrg_819(0).Text, "-", ""))) > val(Trim$(Replace(mskOrg_819(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสศูนย์เครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_819(0).enabled Then mskOrg_819(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Else
         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกศูนย์เครื่องจักรกลด้วย
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ศูนย์เครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskOrg_819(0).enabled Then mskOrg_819(0).SetFocus
         GoTo BEFORE_EXIT
      End If
'*****************************************รหัสประเถทเครื่องจักรกล******************************

      If Trim$(txtEq_819(0).Text) <> "" Or Trim$(txtEq_819(1).Text) <> "" Then
      
         If Trim$(txtEq_819(0).Text) <> "" Then 'ถ้าตัวจากมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_819(0), txtEqDesc_819(0), "รหัสประเภทเครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If txtEq_819(0).enabled Then txtEq_819(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Trim$(txtEq_819(1).Text) <> "" Then 'ถ้าตัวถึงมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_819(1), txtEqDesc_819(1), "รหัสประเภทเครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If txtEq_819(1).enabled Then txtEq_819(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีข้อมูลถึงไม่มีข้อมูลให้ลอกจากให้ถึง
         If Trim$(txtEq_819(0).Text) <> "" And Trim$(txtEq_819(1).Text) = "" Then
            txtEq_819(1).Text = txtEq_819(0).Text
            txtEqDesc_819(1).Text = txtEqDesc_819(0).Text
         End If
         'ถ้าจากไม่มีข้อมูลถึงมีข้อมูล บอกให้กรอกจากด้วย
         If Trim$(txtEq_819(0).Text) = "" And Trim$(txtEq_819(1).Text) <> "" Then
            Call GetResMsg(0, "กรุณากรอกรหัสประเภทเครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_819(0).enabled Then txtEq_819(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง บอกว่าข้อมูลไม่ถูกต้อง
         If val(txtEq_819(0).Text) > val(txtEq_819(1).Text) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสประเภทเครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_819(0).enabled Then txtEq_819(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      Else
         'ถ้าจากและถึงไม่มีข้อมูล บอกให้กรอกด้วย
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "รหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEq_819(0).enabled Then txtEq_819(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      
   Validate_EMS819_820 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS819")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS819", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSF802() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim sMsgCaption As String

Validate_EMSF802 = False





''*************************************ศูนย์เครื่องจักรกล******************************************
'      If Trim$(MskOrgJN2.Text) <> gConstOrgAddressFormat Then
'
'         If Trim$(MskOrgJN2.Text) <> gConstOrgAddressFormat Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
'            If Not Validate_OrgCode(MskOrgJN2, txtDescAddressOwnerJN2, "รหัสศูนย์เครื่องจักรกลจาก", True) Then
'               mLock.UnlockUI
'               If MskOrgJN2.Enabled Then MskOrgJN2.SetFocus
'               GoTo BEFORE_EXIT
'            End If
'         End If
'
'
'         'ถ้าจากไม่มีค่าบังคับให้ใส่ค่า
'      Else
'         If Trim$(MskOrgJN2.Text) = gConstOrgAddressFormat Then
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ศูนย์เครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If MskOrgJN2.Enabled Then MskOrgJN2.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If

   If Not Validate_OrgCode(MskOrgJN2, txtDescAddressOwnerJN2, "ศูนย์เครื่องจักรกล", True) Then
      mLock.UnlockUI
      If MskOrgJN2.enabled Then MskOrgJN2.SetFocus
      GoTo BEFORE_EXIT
   End If

'*************เลขที่จน.1*******************
   If Trim$(txtJN2.Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "เลขที่จน.2", , vbExclamation, MSG_TITLE_EXCLAMATION)
         
      mLock.UnlockUI
      If txtJN2.enabled Then txtJN2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskMachine(MskMachineF802, False, "หมายเลขเครื่องจักรกล") Then
      mLock.UnlockUI
      MskMachineF802.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not GetMachine_No Then
      mLock.UnlockUI
      MskMachineF802.SetFocus
      GoTo BEFORE_EXIT
   End If

Validate_EMSF802 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSF802")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMSF802", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSF801() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim sMsgCaption As String

Validate_EMSF801 = False





''*************************************ศูนย์เครื่องจักรกล******************************************
'      If Trim$(MskOrgJN1.Text) <> gConstOrgAddressFormat Then
'
'         If Trim$(MskOrgJN1.Text) <> gConstOrgAddressFormat Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
'            If Not Validate_OrgCode(MskOrgJN1, txtDescAddressOwnerJN1, "รหัสศูนย์เครื่องจักรกลจาก", True) Then
'               mLock.UnlockUI
'               If MskOrgJN1.Enabled Then MskOrgJN1.SetFocus
'               GoTo BEFORE_EXIT
'            End If
'         End If
'
'
'         'ถ้าจากไม่มีค่าบังคับให้ใส่ค่า
'      Else
'         If Trim$(MskOrgJN1.Text) = gConstOrgAddressFormat Then
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ศูนย์เครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If MskOrgJN1.Enabled Then MskOrgJN1.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If

If Not Validate_OrgCode(MskOrgJN1, txtDescAddressOwnerJN1, "ศูนย์เครื่องจักรกล", True) Then
   mLock.UnlockUI
   If MskOrgJN1.enabled Then MskOrgJN1.SetFocus
   GoTo BEFORE_EXIT
End If

'*************เลขที่จน.1*******************
   If Trim$(txtJN1.Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "เลขที่จน.1", , vbExclamation, MSG_TITLE_EXCLAMATION)
         
      mLock.UnlockUI
      If txtJN1.enabled Then txtJN1.SetFocus
      GoTo BEFORE_EXIT
   End If

Validate_EMSF801 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSF801")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMSF801", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS821_822() As Boolean
On Error GoTo ErrHandle

Dim year As String, year2 As String
Dim month As String, month2 As String
Dim dates As String, dates2 As String
Dim sMsgCaption As String


Validate_EMS821_822 = False
'************************** validate วันที่วันที่อนุมัติ*************************
         If Trim$(mskDate_821(0).Text) <> gConstMskDate Or Trim$(mskDate_821(1).Text) <> gConstMskDate Then
            If Trim$(mskDate_821(0).Text) <> gConstMskDate And Trim$(mskDate_821(1).Text) = gConstMskDate Then ' กรณีอันบนมีข้อมูลอันล่างไม่มี
               If Not Validate_Date(mskDate_821(0).Text, True, , "วันที่จำหน่าย จาก", , False) Then
                  mLock.UnlockUI
                  If mskDate_821(0).enabled Then mskDate_821(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
               mskDate_821(1).Text = mskDate_821(0).Text 'ลอกอันบนให้อันล่างถ้าไม่ได้กรอกอันล่าง
            End If
            If Trim$(mskDate_821(0).Text) = gConstMskDate And Trim$(mskDate_821(1).Text) <> gConstMskDate Then
               Call GetResMsg(0, "กรุณากรอก วันที่จำหน่าย จาก ดัวย", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If mskDate_821(0).enabled Then mskDate_821(0).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not Validate_Date(mskDate_821(0).Text, True, , "วันที่จำหน่าย จาก", , False) Then
               mLock.UnlockUI
               If mskDate_821(0).enabled Then mskDate_821(0).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not Validate_Date(mskDate_821(1).Text, True, , "วันที่จำหน่าย ถึง", , False) Then
               mLock.UnlockUI
               If mskDate_821(1).enabled Then mskDate_821(1).SetFocus
               GoTo BEFORE_EXIT
            End If
            year = right$(mskDate_821(0).Text, 4)
            year2 = right$(mskDate_821(1).Text, 4)
            month = Mid$(mskDate_821(0).Text, 4, 2)
            month2 = Mid$(mskDate_821(1).Text, 4, 2)
            dates = left$(mskDate_821(0).Text, 2)
            dates2 = left$(mskDate_821(1).Text, 2)
            
            If val(year) = val(year2) Then
               If val(month) = val(month2) Then
                   If val(dates) > val(dates2) Then
                     Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง วันที่จำหน่าย จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If mskDate_821(0).enabled Then mskDate_821(0).SetFocus
                     GoTo BEFORE_EXIT
                   End If
               Else
                  If val(month) > val(month2) Then
                     Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง วันที่จำหน่าย จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If mskDate_821(0).enabled Then mskDate_821(0).SetFocus
                     GoTo BEFORE_EXIT
                  End If
               End If
            Else
               If val(year) > val(year2) Then
                  Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง วันที่จำหน่าย จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  If mskDate_821(0).enabled Then mskDate_821(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            Call GetResMsg(0, "กรุณากรอกข้อมูลวันที่จำหน่าย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDate_821(0).enabled Then mskDate_821(0).SetFocus
            GoTo BEFORE_EXIT
         End If
'*************************************ศูนย์เครื่องจักรกล******************************************
      If Trim$(mskOrg_821(0).Text) <> gConstOrgFormat Or Trim$(mskOrg_821(1).Text) <> gConstOrgFormat Then
         
         If Trim$(mskOrg_821(0).Text) <> gConstOrgFormat Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_821(0), txtOrgDesc_821(0), "รหัสศูนย์เครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If mskOrg_821(0).enabled Then mskOrg_821(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(mskOrg_821(1).Text) <> gConstOrgFormat Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_821(1), txtOrgDesc_821(1), "รหัสศูนย์เครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If mskOrg_821(1).enabled Then mskOrg_821(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(mskOrg_821(0).Text) <> gConstOrgFormat And Trim$(mskOrg_821(1).Text) = gConstOrgFormat Then
            mskOrg_821(1).Text = mskOrg_821(0).Text
            txtOrgDesc_821(1).Text = txtOrgDesc_821(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(mskOrg_821(0).Text) = gConstOrgFormat And Trim$(mskOrg_821(1).Text) <> gConstOrgFormat Then
            Call GetResMsg(0, "กรุณากรอกรหัสศูนย์เครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_821(0).enabled Then mskOrg_821(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(mskOrg_821(0).Text, "-", ""))) > val(Trim$(Replace(mskOrg_821(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสศูนย์เครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_821(0).enabled Then mskOrg_821(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Else
         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกศูนย์เครื่องจักรกลด้วย
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ศูนย์เครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskOrg_821(0).enabled Then mskOrg_821(0).SetFocus
         GoTo BEFORE_EXIT
      End If
'*****************************************รหัสประเภทเครื่องจักรกล******************************

      If Trim$(txtEq_821(0).Text) <> "" Or Trim$(txtEq_821(1).Text) <> "" Then
      
         If Trim$(txtEq_821(0).Text) <> "" Then 'ถ้าตัวจากมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_821(0), txtEqDesc_821(0), "รหัสประเภทเครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If txtEq_821(0).enabled Then txtEq_821(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Trim$(txtEq_821(1).Text) <> "" Then 'ถ้าตัวถึงมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_821(1), txtEqDesc_821(1), "รหัสประเภทเครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If txtEq_821(1).enabled Then txtEq_821(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีข้อมูลถึงไม่มีข้อมูลให้ลอกจากให้ถึง
         If Trim$(txtEq_821(0).Text) <> "" And Trim$(txtEq_821(1).Text) = "" Then
            txtEq_821(1).Text = txtEq_821(0).Text
            txtEqDesc_821(1).Text = txtEqDesc_821(0).Text
         End If
         'ถ้าจากไม่มีข้อมูลถึงมีข้อมูล บอกให้กรอกจากด้วย
         If Trim$(txtEq_821(0).Text) = "" And Trim$(txtEq_821(1).Text) <> "" Then
            Call GetResMsg(0, "กรุณากรอกรหัสประเภทเครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_821(0).enabled Then txtEq_821(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง บอกว่าข้อมูลไม่ถูกต้อง
         If val(txtEq_821(0).Text) > val(txtEq_821(1).Text) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสประเภทเครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_821(0).enabled Then txtEq_821(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      Else
         'ถ้าจากและถึงไม่มีข้อมูล บอกให้กรอกด้วย
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "รหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEq_821(0).enabled Then txtEq_821(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not CheckOrgFromTo(mskOrg_821(0).Text, mskOrg_821(1).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
         mLock.UnlockUI
         If mskOrg_821(0).enabled Then mskOrg_821(0).SetFocus
            GoTo BEFORE_EXIT
      End If
      
   Validate_EMS821_822 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS821_822")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS821_822", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS823_824_D02() As Boolean
On Error GoTo ErrHandle

Dim year As String, year2 As String
Dim month As String, month2 As String
Dim dates As String, dates2 As String
Dim sMsgCaption As String
Dim Index As Long
Dim sMsg As String

Validate_EMS823_824_D02 = False

   If Not Validate_Year(txtYear_823, True) Then
      mLock.UnlockUI
      If txtYear_823.enabled Then txtYear_823.SetFocus
      GoTo BEFORE_EXIT
   End If

'************************** validate วันที่วันที่อนุมัติ*************************
         If Trim$(mskDate_823(0).Text) <> gConstMskDate Or Trim$(mskDate_823(1).Text) <> gConstMskDate Then
            If Trim$(mskDate_823(0).Text) <> gConstMskDate And Trim$(mskDate_823(1).Text) = gConstMskDate Then ' กรณีอันบนมีข้อมูลอันล่างไม่มี
               If Not Validate_Date(mskDate_823(0).Text, True, , "วันที่จำหน่าย จาก", , False) Then
                  mLock.UnlockUI
                  If mskDate_823(0).enabled Then mskDate_823(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
               mskDate_823(1).Text = mskDate_823(0).Text 'ลอกอันบนให้อันล่างถ้าไม่ได้กรอกอันล่าง
            End If
            If Trim$(mskDate_823(0).Text) = gConstMskDate And Trim$(mskDate_823(1).Text) <> gConstMskDate Then
               Call GetResMsg(0, "กรุณากรอก วันที่จำหน่าย จาก ดัวย", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If mskDate_823(0).enabled Then mskDate_823(0).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not Validate_Date(mskDate_823(0).Text, True, , "วันที่จำหน่าย จาก", , False) Then
               mLock.UnlockUI
               If mskDate_823(0).enabled Then mskDate_823(0).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not Validate_Date(mskDate_823(1).Text, True, , "วันที่จำหน่าย ถึง", , False) Then
               mLock.UnlockUI
               If mskDate_823(1).enabled Then mskDate_823(1).SetFocus
               GoTo BEFORE_EXIT
            End If
            year = right$(mskDate_823(0).Text, 4)
            year2 = right$(mskDate_823(1).Text, 4)
            month = Mid$(mskDate_823(0).Text, 4, 2)
            month2 = Mid$(mskDate_823(1).Text, 4, 2)
            dates = left$(mskDate_823(0).Text, 2)
            dates2 = left$(mskDate_823(1).Text, 2)
            
            If val(year) = val(year2) Then
               If val(month) = val(month2) Then
                   If val(dates) > val(dates2) Then
                     Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง วันที่จำหน่าย จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If mskDate_823(0).enabled Then mskDate_823(0).SetFocus
                     GoTo BEFORE_EXIT
                   End If
               Else
                  If val(month) > val(month2) Then
                     Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง วันที่จำหน่าย จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If mskDate_823(0).enabled Then mskDate_823(0).SetFocus
                     GoTo BEFORE_EXIT
                  End If
               End If
            Else
               If val(year) > val(year2) Then
                  Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง วันที่จำหน่าย จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  If mskDate_823(0).enabled Then mskDate_823(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            Call GetResMsg(0, "กรุณากรอกข้อมูลวันที่จำหน่าย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDate_823(0).enabled Then mskDate_823(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      
'*****************************************รหัสประเถทเครื่องจักรกล******************************
      If Trim$(txtEq_Type823(0).Text) <> "" Or Trim$(txtEq_Type823(1).Text) <> "" Then
      
         If Trim$(txtEq_Type823(0).Text) <> "" Then 'ถ้าตัวจากมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_Type823(0), txtDescEq_Type823(0), "รหัสประเภทเครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If txtEq_Type823(0).enabled Then txtEq_Type823(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Trim$(txtEq_Type823(1).Text) <> "" Then 'ถ้าตัวถึงมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_Type823(1), txtDescEq_Type823(1), "รหัสประเภทเครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If txtEq_Type823(1).enabled Then txtEq_Type823(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีข้อมูลถึงไม่มีข้อมูลให้ลอกจากให้ถึง
         If Trim$(txtEq_Type823(0).Text) <> "" And Trim$(txtEq_Type823(1).Text) = "" Then
            txtEq_Type823(1).Text = txtEq_Type823(0).Text
            txtDescEq_Type823(1).Text = txtDescEq_Type823(0).Text
         End If
         'ถ้าจากไม่มีข้อมูลถึงมีข้อมูล บอกให้กรอกจากด้วย
         If Trim$(txtEq_Type823(0).Text) = "" And Trim$(txtEq_Type823(1).Text) <> "" Then
            Call GetResMsg(0, "กรุณากรอกรหัสประเภทเครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_Type823(0).enabled Then txtEq_Type823(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง บอกว่าข้อมูลไม่ถูกต้อง
         If val(txtEq_Type823(0).Text) > val(txtEq_Type823(1).Text) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสประเภทเครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_Type823(0).enabled Then txtEq_Type823(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      Else
         'ถ้าจากและถึงไม่มีข้อมูล บอกให้กรอกด้วย
'         If Trim$(txtEq_Type823(0).Text) = "" Then
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "รหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If txtEq_Type823(0).Enabled Then txtEq_Type823(0).SetFocus
'         GoTo BEFORE_EXIT
'         End If
      End If
'*****************************************รหัสประเถทเครื่องจักรกล******************************

'*************************************ศูนย์เครื่องจักรกล******************************************
   If mskOrg_823(0).Text <> gConstOrgAddressFormat Or mskOrg_823(1).Text <> gConstOrgAddressFormat Then
      
      Index = 0   ' จาก
      If Index = 0 Then sMsg = "ศูนย์เครื่องจักรกลจาก" Else sMsg = "ศูนย์เครื่องจักรกลถึง"
         
      If Not Validate_OrgCode(mskOrg_823(Index), txtOrgDesc_823(Index), sMsg) Then GoTo BEFORE_EXIT
      
      Index = 1  'ถึง
      If Index = 0 Then sMsg = "ศูนย์เครื่องจักรกลจาก" Else sMsg = "ศูนย์เครื่องจักรกลถึง"
      
      If mskOrg_823(Index).Text = gConstOrgAddressFormat Then
         mskOrg_823(Index).Text = mskOrg_823(0).Text   ' set  ศูนย์เครื่องจักรกล จาก ให้ ถึง
         mskOrg_823(Index).tag = mskOrg_823(0).tag    ' set  ศูนย์เครื่องจักรกล จาก ให้ ถึง
         txtOrgDesc_823(Index).Text = txtOrgDesc_823(0).Text
         GoTo STEP_OUT_ORG
      End If
      
      If Not Validate_OrgCode(mskOrg_823(Index), txtOrgDesc_823(Index), sMsg) Then GoTo BEFORE_EXIT
      
STEP_OUT_ORG:
      
      If val(Replace(Replace(mskOrg_823(0).Text, "-", ""), "_", "")) > val(Replace(Replace(mskOrg_823(1).Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องศูนย์เครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskOrg_823(0).enabled Then mskOrg_823(0).SetFocus
         GoTo BEFORE_EXIT
      End If

   End If
      
   Validate_EMS823_824_D02 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS823_824_D02")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS823_824_D02", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS818_D01() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS818_D01 = False

   If Not Validate_Year(txtYear_818, True) Then
      mLock.UnlockUI
      If txtYear_818.enabled Then txtYear_818.SetFocus
      GoTo BEFORE_EXIT
   End If

 'If OptType_806(0).Value Then

'*************************************ศูนย์เครื่องจักรกล******************************************
      If Trim$(MskAddressOwner_818(0).Text) <> gConstOrgFormat Or Trim$(MskAddressOwner_818(1).Text) <> gConstOrgFormat Then
         
         If Trim$(MskAddressOwner_818(0).Text) <> gConstOrgFormat Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(MskAddressOwner_818(0), txtDescAddressOwner_818(0), "รหัสศูนย์เครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If MskAddressOwner_818(0).enabled Then MskAddressOwner_818(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(MskAddressOwner_818(1).Text) <> gConstOrgFormat Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(MskAddressOwner_818(1), txtDescAddressOwner_818(1), "รหัสศูนย์เครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If MskAddressOwner_818(1).enabled Then MskAddressOwner_818(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(MskAddressOwner_818(0).Text) <> gConstOrgFormat And Trim$(MskAddressOwner_818(1).Text) = gConstOrgFormat Then
            MskAddressOwner_818(1).Text = MskAddressOwner_818(0).Text
            txtDescAddressOwner_818(1).Text = txtDescAddressOwner_818(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(MskAddressOwner_818(0).Text) = gConstOrgFormat And Trim$(MskAddressOwner_818(1).Text) <> gConstOrgFormat Then
            Call GetResMsg(0, "กรุณากรอกรหัสศูนย์เครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If MskAddressOwner_818(0).enabled Then MskAddressOwner_818(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(MskAddressOwner_818(0).Text, "-", ""))) > val(Trim$(Replace(MskAddressOwner_818(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสศูนย์เครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If MskAddressOwner_818(0).enabled Then MskAddressOwner_818(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Else
         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกศูนย์เครื่องจักรกลด้วย
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ศูนย์เครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskAddressOwner_818(0).enabled Then MskAddressOwner_818(0).SetFocus
         GoTo BEFORE_EXIT
      End If


Validate_EMS818_D01 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS818_D01")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS818_D01", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS815() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Dim sCode As String
Dim Index As Long
Dim sMsg As String
Dim errcode As Long

   Validate_EMS815 = False

   If Not Validate_Year(txtYear_815, True) Then
      mLock.UnlockUI
      If txtYear_815.enabled Then txtYear_815.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskOrg_812(2).Text = gConstOrgAddressFormat Then mskOrg_812(2).Text = mskOrg_812(3).Text
   
   If mskOrg_812(3).Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg_812(3).Text, sOrgCode, sOrgSubCode)
      mskOrg_812(3).Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(mskOrg_812(3), True, "รหัสศูนย์เครื่องจักรกล จาก") Then
         mLock.UnlockUI
         If mskOrg_812(3).enabled Then mskOrg_812(3).SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg_812(3), "รหัสศูนย์เครื่องจักรกล จาก", txtOrgDesc_812(3)) Then
            mLock.UnlockUI
            If mskOrg_812(3).enabled Then mskOrg_812(3).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
  
   If mskOrg_812(2).Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg_812(2).Text, sOrgCode, sOrgSubCode)
      mskOrg_812(2).Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(mskOrg_812(2), True, "รหัสศูนย์เครื่องจักรกล ถึง") Then
         mLock.UnlockUI
         If mskOrg_812(2).enabled Then mskOrg_812(2).SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg_812(2), "รหัสศูนย์เครื่องจักรกล ถึง", txtOrgDesc_812(2)) Then
            mLock.UnlockUI
            If mskOrg_812(2).enabled Then mskOrg_812(2).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
  
   If Not CheckOrgFromTo(mskOrg_812(3).Text, mskOrg_812(2).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If mskOrg_812(3).enabled Then mskOrg_812(3).SetFocus
      GoTo BEFORE_EXIT
   End If
   
Validate_EMS815 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS815")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS815", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS825() As Boolean
Dim sOrgCode As String, sOrgSubCode As String
   On Error GoTo ErrHandle
   Validate_EMS825 = False
   If Not Validate_Year(txtBudgetYear, True) Then
      mLock.UnlockUI
      If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If (txtTimeNo.Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ครั้งที่ ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTimeNo.enabled Then txtTimeNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskOrg_819(4).Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg_819(4).Text, sOrgCode, sOrgSubCode)
      mskOrg_819(4).Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(mskOrg_819(4), True, "ศูนย์เครื่องจักรกล จาก") Then
         mLock.UnlockUI
         If mskOrg_819(4).enabled Then mskOrg_819(4).SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg_819(4), "ศูนย์เครื่องจักรกล จาก", txtOrgDesc_819(4)) Then
            mLock.UnlockUI
            If mskOrg_819(4).enabled Then mskOrg_819(4).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrg_819(5).Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg_819(5).Text, sOrgCode, sOrgSubCode)
      mskOrg_819(5).Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(mskOrg_819(5), True, "ศูนย์เครื่องจักรกล ถึง") Then
         mLock.UnlockUI
         If mskOrg_819(5).enabled Then mskOrg_819(5).SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg_819(5), "ศูนย์เครื่องจักรกล ถึง ", txtOrgDesc_819(5)) Then
            mLock.UnlockUI
            If mskOrg_819(5).enabled Then mskOrg_819(5).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Trim$(txtEq_819(5).Text) <> "" Then
      If Not Validate_EQ_TypeCode(txtEq_819(5), txtEqDesc_819(5), "รหัสประเภทเครื่องจักรกลจาก", True) Then
         mLock.UnlockUI
         If txtEq_819(5).enabled Then txtEq_819(5).SetFocus
            GoTo BEFORE_EXIT
      End If
   End If
         
   If Trim$(txtEq_819(4).Text) = "" Then
      txtEq_819(4).Text = Trim$(txtEq_819(5).Text)
   End If
   
   If Trim$(txtEq_819(4).Text) <> "" Then
      If Not Validate_EQ_TypeCode(txtEq_819(4), txtEqDesc_819(4), "รหัสประเภทเครื่องจักรกลถึง", False) Then
         mLock.UnlockUI
         If txtEq_819(4).enabled Then txtEq_819(4).SetFocus
            GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckOrgFromTo(mskOrg_819(4).Text, mskOrg_819(5).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If mskOrg_819(4).enabled Then mskOrg_819(4).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_EMS825 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS825")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS825", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS827() As Boolean
Dim sOrgCode As String, sOrgSubCode As String
   On Error GoTo ErrHandle
   Validate_EMS827 = False
   If Not Validate_Year(txtBudgetYear, True) Then
      mLock.UnlockUI
      If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskOrg_819(4).Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg_819(4).Text, sOrgCode, sOrgSubCode)
      mskOrg_819(4).Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(mskOrg_819(4), True, "ศูนย์เครื่องจักรกล จาก") Then
         mLock.UnlockUI
         If mskOrg_819(4).enabled Then mskOrg_819(4).SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg_819(4), "ศูนย์เครื่องจักรกล จาก", txtOrgDesc_819(4)) Then
            mLock.UnlockUI
            If mskOrg_819(4).enabled Then mskOrg_819(4).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrg_819(5).Text = gConstOrgAddressFormat Then
      mskOrg_819(5).Text = mskOrg_819(4).Text
   End If
   
   If mskOrg_819(5).Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg_819(5).Text, sOrgCode, sOrgSubCode)
      mskOrg_819(5).Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(mskOrg_819(5), True, "ศูนย์เครื่องจักรกล ถึง") Then
         mLock.UnlockUI
         If mskOrg_819(5).enabled Then mskOrg_819(5).SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg_819(5), "ศูนย์เครื่องจักรกล ถึง ", txtOrgDesc_819(5)) Then
            mLock.UnlockUI
            If mskOrg_819(5).enabled Then mskOrg_819(5).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Trim$(txtEq_819(5).Text) <> "" Then
      If Not Validate_EQ_TypeCode(txtEq_819(5), txtEqDesc_819(5), "รหัสประเภทเครื่องจักรกลจาก", True) Then
         mLock.UnlockUI
         If txtEq_819(5).enabled Then txtEq_819(5).SetFocus
            GoTo BEFORE_EXIT
      End If
   End If
         
         If txtEq_819(4).Text = "" Then
            txtEq_819(4).Text = txtEq_819(5).Text
         End If
         
   If Trim$(txtEq_819(4).Text) <> "" Then
      If Not Validate_EQ_TypeCode(txtEq_819(4), txtEqDesc_819(4), "รหัสประเภทเครื่องจักรกลถึง", False) Then
         mLock.UnlockUI
         If txtEq_819(4).enabled Then txtEq_819(4).SetFocus
            GoTo BEFORE_EXIT
      End If
   End If
   
   
   If Not CheckOrgFromTo(mskOrg_819(4).Text, mskOrg_819(5).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If mskOrg_819(4).enabled Then mskOrg_819(4).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_EMS827 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS825")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS825", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS826() As Boolean
Dim sOrgCode As String, sOrgSubCode As String
   On Error GoTo ErrHandle
   Validate_EMS826 = False
   If Not Validate_Year(txtBudgetYear826, True) Then
      mLock.UnlockUI
      If txtBudgetYear826.enabled Then txtBudgetYear826.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskOrg_819(3).Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg_819(3).Text, sOrgCode, sOrgSubCode)
      mskOrg_819(3).Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(mskOrg_819(3), True, "ศูนย์เครื่องจักรกล จาก") Then
         mLock.UnlockUI
         If mskOrg_819(3).enabled Then mskOrg_819(3).SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg_819(3), "ศูนย์เครื่องจักรกล จาก", txtOrgDesc_819(3)) Then
            mLock.UnlockUI
            If mskOrg_819(3).enabled Then mskOrg_819(3).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrg_819(2).Text = gConstOrgAddressFormat Then
      mskOrg_819(2).Text = mskOrg_819(3).Text
   End If
   
   If mskOrg_819(2).Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg_819(2).Text, sOrgCode, sOrgSubCode)
      mskOrg_819(2).Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(mskOrg_819(2), True, "ศูนย์เครื่องจักรกล ถึง") Then
         mLock.UnlockUI
         If mskOrg_819(2).enabled Then mskOrg_819(2).SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg_819(2), "ศูนย์เครื่องจักรกล ถึง ", txtOrgDesc_819(2)) Then
            mLock.UnlockUI
            If mskOrg_819(2).enabled Then mskOrg_819(2).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
    If Trim$(txtEq_819(2).Text) <> "" Then
      If Not Validate_EQ_TypeCode(txtEq_819(2), txtEqDesc_819(2), "รหัสประเภทเครื่องจักรกลจาก", False) Then
         mLock.UnlockUI
         If txtEq_819(2).enabled Then txtEq_819(2).SetFocus
            GoTo BEFORE_EXIT
      End If
   End If
   
         If txtEq_819(3).Text = "" Then
            txtEq_819(3).Text = txtEq_819(2).Text
         End If
         
   If Trim$(txtEq_819(3).Text) <> "" Then
      If Not Validate_EQ_TypeCode(txtEq_819(3), txtEqDesc_819(3), "รหัสประเภทเครื่องจักรกลถึง", True) Then
         mLock.UnlockUI
         If txtEq_819(3).enabled Then txtEq_819(3).SetFocus
            GoTo BEFORE_EXIT
      End If
   End If
         
   If Not CheckOrgFromTo(mskOrg_819(3).Text, mskOrg_819(2).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If mskOrg_819(3).enabled Then mskOrg_819(3).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_EMS826 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS826")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS826", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS830() As Boolean
   On Error GoTo ErrHandle
   Validate_EMS830 = False
   If Not Validate_Year(txtBudgetYear830, True) Then
      mLock.UnlockUI
      If txtBudgetYear830.enabled Then txtBudgetYear830.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEq_819(7).Text) <> "" Then
      If Not Validate_EQ_TypeCode(txtEq_819(7), txtEqDesc_819(7), "รหัสประเภทเครื่องจักรกลจาก", True) Then
         mLock.UnlockUI
         If txtEq_819(7).enabled Then txtEq_819(7).SetFocus
            GoTo BEFORE_EXIT
      End If
   End If
   
If txtEq_819(6).Text = "" Then
   txtEq_819(6).Text = txtEq_819(5).Text
End If

   If Trim$(txtEq_819(6).Text) <> "" Then
      If Not Validate_EQ_TypeCode(txtEq_819(6), txtEqDesc_819(6), "รหัสประเภทเครื่องจักรกลถึง", False) Then
         mLock.UnlockUI
         If txtEq_819(6).enabled Then txtEq_819(6).SetFocus
            GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_EMS830 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS830")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS830", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS812_813_814() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS812_813_814 = False

'************************** validate วันที่วันที่อนุมัติ*************************
'      If TreeReport.SelectedItem.Key = "EMSR812","EMSR812","EMSR812" Then
'************************************ year ************************************
      If Not Validate_Year(txtYear_812, True) Then
         mLock.UnlockUI
         If txtYear_812.enabled Then txtYear_812.SetFocus
         GoTo BEFORE_EXIT
      End If
      
         If Trim$(mskDate_812.Text) = "__/__/____" Then
'            Call GetResMsg(0, "กรุณากรอกข้อมูลวันที่อนุมัติ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            If mskDate_812.Enabled Then mskDate_812.SetFocus
'            GoTo BEFORE_EXIT
         Else
            If Not Validate_Date(mskDate_812.Text, True, , "วันที่อนุมัติ", , False) Then
               mLock.UnlockUI
               If mskDate_812.enabled = True Then mskDate_812.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If mskDate.Text <> gConstMskDate And txtYear_812.Text <> "" Then
               If Not Validate_Date_InBudgetYear(mskDate_812.Text, txtYear_812.Text) Then
                  mLock.UnlockUI
                  If mskDate_812.enabled = True Then mskDate_812.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
'      End If

'************************************* seq, time no *********************************
      If Not Validate_Times_No(txtSeq_812, False) Then
         mLock.UnlockUI
         If txtSeq_812.enabled Then txtSeq_812.SetFocus
         GoTo BEFORE_EXIT
      End If

' 'If OptType_806(0).Value Then

 

'*****************************************รหัสประเถทเครื่องจักรกล******************************

      If Trim$(txtEq_Type812(0).Text) <> "" Or Trim$(txtEq_Type812(1).Text) <> "" Then
      
         If Trim$(txtEq_Type812(0).Text) <> "" Then 'ถ้าตัวจากมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_Type812(0), txtDescEq_Type812(0), "รหัสประเภทเครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If txtEq_Type812(0).enabled Then txtEq_Type812(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Trim$(txtEq_Type812(1).Text) <> "" Then 'ถ้าตัวถึงมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_Type812(1), txtDescEq_Type812(1), "รหัสประเภทเครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If txtEq_Type812(1).enabled Then txtEq_Type812(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีข้อมูลถึงไม่มีข้อมูลให้ลอกจากให้ถึง
         If Trim$(txtEq_Type812(0).Text) <> "" And Trim$(txtEq_Type812(1).Text) = "" Then
            txtEq_Type812(1).Text = txtEq_Type812(0).Text
            txtDescEq_Type812(1).Text = txtDescEq_Type812(0).Text
         End If
         'ถ้าจากไม่มีข้อมูลถึงมีข้อมูล บอกให้กรอกจากด้วย
         If Trim$(txtEq_Type812(0).Text) = "" And Trim$(txtEq_Type812(1).Text) <> "" Then
            Call GetResMsg(0, "กรุณากรอกรหัสประเภทเครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_Type812(0).enabled Then txtEq_Type812(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง บอกว่าข้อมูลไม่ถูกต้อง
         If val(txtEq_Type812(0).Text) > val(txtEq_Type812(1).Text) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสประเภทเครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_Type812(0).enabled Then txtEq_Type812(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      Else
         'ถ้าจากและถึงไม่มีข้อมูล บอกให้กรอกด้วย
         If Trim$(txtEq_Type812(0).Text) = "" Then
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "รหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEq_Type812(0).enabled Then txtEq_Type812(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
'*****************************************รหัสประเถทเครื่องจักรกล******************************

'*************************************ศูนย์เครื่องจักรกล******************************************
   If mskOrg_812(0).Text <> gConstOrgAddressFormat Or mskOrg_812(1).Text <> gConstOrgAddressFormat Then
      
      Index = 0   ' จาก
      If Index = 0 Then sMsg = "ศูนย์เครื่องจักรกลจาก" Else sMsg = "ศูนย์เครื่องจักรกลถึง"
         
      If Not Validate_OrgCode(mskOrg_812(Index), txtOrgDesc_812(Index), sMsg) Then GoTo BEFORE_EXIT
      
      Index = 1  'ถึง
      If Index = 0 Then sMsg = "ศูนย์เครื่องจักรกลจาก" Else sMsg = "ศูนย์เครื่องจักรกลถึง"
      
      If mskOrg_812(Index).Text = gConstOrgAddressFormat Then
         mskOrg_812(Index).Text = mskOrg_812(0).Text   ' set  ศูนย์เครื่องจักรกล จาก ให้ ถึง
         mskOrg_812(Index).tag = mskOrg_812(0).tag    ' set  ศูนย์เครื่องจักรกล จาก ให้ ถึง
         txtOrgDesc_812(Index).Text = txtOrgDesc_812(0).Text
         GoTo STEP_OUT_ORG
      End If
      
      If Not Validate_OrgCode(mskOrg_812(Index), txtOrgDesc_812(Index), sMsg) Then GoTo BEFORE_EXIT
      
STEP_OUT_ORG:
      
      If val(Replace(Replace(mskOrg_812(0).Text, "-", ""), "_", "")) > val(Replace(Replace(mskOrg_812(1).Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องศูนย์เครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskOrg_812(0).enabled Then mskOrg_812(0).SetFocus
         GoTo BEFORE_EXIT
      End If

   End If

   If Not CheckOrgFromTo(txtEq_Type812(0).Text, txtEq_Type812(1).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtEq_Type812(0).enabled Then txtEq_Type812(0).SetFocus
      GoTo BEFORE_EXIT
   End If


Validate_EMS812_813_814 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS812_813_814")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS812_813_814", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS809_810_811() As Boolean
On Error GoTo ErrHandle

   Validate_EMS809_810_811 = False

   If Not Validate_Year(txtYear_809, True) Then
      mLock.UnlockUI
      If txtYear_803.enabled Then txtYear_809.SetFocus
      GoTo BEFORE_EXIT
   End If
'-----
If mskDate.Text = gConstMskDate Then
'   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   mskDate.SetFocus
'   GoTo BEFORE_EXIT
Else
   mLock.UnlockUI
   If Not Validate_Date(mskDate.Text, True, , "วันที่อนุมัติ", , False) Then
      'Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่อนุมัติ", " [DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      'If mskDate.Enabled Then mskDate.SetFocus
      mLock.UnlockUI
      If mskDate.enabled = True Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate.Text <> gConstMskDate Then
      If Not Validate_Date_InBudgetYear(mskDate.Text, txtYear_809.Text) Then
         mLock.UnlockUI
         If mskDate.enabled = True Then mskDate.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If
'-----
   If Trim$(txtSeq_809.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSeq_809.SetFocus
      GoTo BEFORE_EXIT
   Else

      If Not CheckNumberFloating(txtSeq_809.Text, "99") Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่", " [ตัวเลขไม่เกิน 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtSeq_809.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

Validate_EMS809_810_811 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS809_810_811")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS809_810_811", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS816_817() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim sMsgCaption As String

Validate_EMS816_817 = False

'************************** validate วันที่วันที่อนุมัติ*************************
      If mTreeSelectedKey = "EMSR817" Then
         If Trim$(mskDate_817.Text) = gConstMskDate Then
'            Call GetResMsg(0, "กรุณากรอกข้อมูลวันที่อนุมัติ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            If mskDate_817.Enabled Then mskDate_817.SetFocus
'            GoTo BEFORE_EXIT
         Else
            If Not Validate_Date_MaskEd(mskDate_817, "วันที่อนุมัติ", True) Then
               mLock.UnlockUI
               If mskDate_817.enabled Then mskDate_817.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
'************************************ year ************************************
      If Not Validate_Year(txtYear_816, True) Then
         mLock.UnlockUI
         If txtYear_816.enabled Then txtYear_816.SetFocus
         GoTo BEFORE_EXIT
      End If
'************************************* time no *********************************
      If Not Validate_Times_No(txtSeq_816, True) Then
         mLock.UnlockUI
         If txtSeq_816.enabled Then txtSeq_816.SetFocus
         GoTo BEFORE_EXIT
      End If
'*************************************ศูนย์เครื่องจักรกล******************************************
      If Trim$(mskOrg_816(0).Text) <> gConstOrgFormat Or Trim$(mskOrg_816(1).Text) <> gConstOrgFormat Then
         
         If Trim$(mskOrg_816(0).Text) <> gConstOrgFormat Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_816(0), txtOrgDesc_816(0), "รหัสศูนย์เครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If mskOrg_816(0).enabled Then mskOrg_816(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(mskOrg_816(1).Text) <> gConstOrgFormat Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_816(1), txtOrgDesc_816(1), "รหัสศูนย์เครื่องจักรกลถึง", True) Then
               mLock.UnlockUI
               If mskOrg_816(1).enabled Then mskOrg_816(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(mskOrg_816(0).Text) <> gConstOrgFormat And Trim$(mskOrg_816(1).Text) = gConstOrgFormat Then
            mskOrg_816(1).Text = mskOrg_816(0).Text
            txtOrgDesc_816(1).Text = txtOrgDesc_816(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(mskOrg_816(0).Text) = gConstOrgFormat And Trim$(mskOrg_816(1).Text) <> gConstOrgFormat Then
            Call GetResMsg(0, "กรุณากรอกรหัสศูนย์เครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_816(0).enabled Then mskOrg_816(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(mskOrg_816(0).Text, "-", ""))) > val(Trim$(Replace(mskOrg_816(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสศูนย์เครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_816(0).enabled Then mskOrg_816(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
'      Else
'         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกศูนย์เครื่องจักรกลด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ศูนย์เครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If mskOrg_816(0).Enabled Then mskOrg_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If
'*****************************************รหัสประเถทเครื่องจักรกล******************************

      If Trim$(txtEq_816(0).Text) <> "" Or Trim$(txtEq_816(1).Text) <> "" Then
      
         If Trim$(txtEq_816(0).Text) <> "" Then 'ถ้าตัวจากมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_816(0), txtEqDesc_816(0), "รหัสประเภทเครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If txtEq_816(0).enabled Then txtEq_816(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Trim$(txtEq_816(1).Text) <> "" Then 'ถ้าตัวถึงมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_TypeCode(txtEq_816(1), txtEqDesc_816(1), "รหัสประเภทเครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If txtEq_816(1).enabled Then txtEq_816(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีข้อมูลถึงไม่มีข้อมูลให้ลอกจากให้ถึง
         If Trim$(txtEq_816(0).Text) <> "" And Trim$(txtEq_816(1).Text) = "" Then
            txtEq_816(1).Text = txtEq_816(0).Text
            txtEqDesc_816(1).Text = txtEqDesc_816(0).Text
         End If
         'ถ้าจากไม่มีข้อมูลถึงมีข้อมูล บอกให้กรอกจากด้วย
         If Trim$(txtEq_816(0).Text) = "" And Trim$(txtEq_816(1).Text) <> "" Then
            Call GetResMsg(0, "กรุณากรอกรหัสประเภทเครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_816(0).enabled Then txtEq_816(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง บอกว่าข้อมูลไม่ถูกต้อง
         If val(txtEq_816(0).Text) > val(txtEq_816(1).Text) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสประเภทเครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEq_816(0).enabled Then txtEq_816(0).SetFocus
            GoTo BEFORE_EXIT
         End If
'      Else
'         'ถ้าจากและถึงไม่มีข้อมูล บอกให้กรอกด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "รหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If txtEq_816(0).Enabled Then txtEq_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If
Validate_EMS816_817 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS816_817")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS816_817", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS806_807_808() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS806_807_808 = False

   If Not OptType_806(0).value And Not OptType_806(1).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "แบ่งตาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptType_806(0).enabled Then OptType_806(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not OptType_806(2).value And Not OptType_806(3).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "คณะอนุกรรมการพิจารณา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptType_806(2).enabled Then OptType_806(2).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Year(txtYear_806, True) Then
      mLock.UnlockUI
      If txtYear_806.enabled Then txtYear_806.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If OptType_806(3).value = True Then
      If Trim$(txtSeq_806.Text) = "" Then
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ครั้งที่", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtSeq_806.enabled Then txtSeq_806.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   

 'If OptType_806(0).Value Then

      ''############################## ศูนย์เครื่องจักรกล ########################################
      
      Index = 0   ' จาก
      If Index = 0 Then sMsg = "ศูนย์เครื่องจักรกลจาก" Else sMsg = "ศูนย์เครื่องจักรกลถึง"
         
      If Trim$(MskAddressOwner_806(Index).Text) <> gConstOrgAddressFormat Then
         If Not Validate_OrgCode(MskAddressOwner_806(Index), txtDescAddressOwner_806(Index), sMsg) Then GoTo BEFORE_EXIT
      End If
      
      Index = 1  'ถึง
      If Index = 0 Then sMsg = "ศูนย์เครื่องจักรกลจาก" Else sMsg = "ศูนย์เครื่องจักรกลถึง"
      
      If MskAddressOwner_806(Index).Text = gConstOrgAddressFormat Then
         MskAddressOwner_806(Index).Text = MskAddressOwner_806(0).Text   ' set  ศูนย์เครื่องจักรกล จาก ให้ ถึง
         MskAddressOwner_806(Index).tag = MskAddressOwner_806(0).tag    ' set  ศูนย์เครื่องจักรกล จาก ให้ ถึง
         txtDescAddressOwner_806(Index).Text = txtDescAddressOwner_806(0).Text
         GoTo STEP_OUT_ORG
      End If
      
      If Not Validate_OrgCode(MskAddressOwner_806(Index), txtDescAddressOwner_806(Index), sMsg) Then GoTo BEFORE_EXIT
      
STEP_OUT_ORG:
      
      If val(Replace(Replace(MskAddressOwner_806(0).Text, "-", ""), "_", "")) > val(Replace(Replace(MskAddressOwner_806(1).Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องศูนย์เครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskAddressOwner_806(0).enabled Then MskAddressOwner_806(0).SetFocus
         GoTo BEFORE_EXIT
      End If


'ElseIf OptType_806(1).Value Then

''############################## รหัสประเภทเครื่องจักรกล ########################################

      Index = 0   ' จาก
      If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
      
      If Trim$(txtEq_Type806(Index).Text) <> "" Then
         If Not Validate_EQ_TypeCode(txtEq_Type806(Index), txtDescEq_Type806(Index), sMsg) Then
            mLock.UnlockUI
            If txtEq_Type806(Index).enabled Then txtEq_Type806(Index).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      Index = 1  'ถึง
      If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
      
      If Trim$(txtEq_Type806(Index).Text) = "" Then
         txtEq_Type806(Index).Text = txtEq_Type806(0).Text   ' set  รหัสประเภทเครื่องจักรกล จาก ให้ ถึง
         txtDescEq_Type806(Index).Text = txtDescEq_Type806(0).Text
         GoTo STEP_OUT_EQ_TYPE
      End If
      
      If Not Validate_EQ_TypeCode(txtEq_Type806(Index), txtDescEq_Type806(Index), sMsg) Then
         mLock.UnlockUI
         If txtEq_Type806(Index).enabled Then txtEq_Type806(Index).SetFocus
         GoTo BEFORE_EXIT
      End If
      
STEP_OUT_EQ_TYPE:
      
      If val(Replace(Replace(txtEq_Type806(0).Text, "-", ""), "_", "")) > val(Replace(Replace(txtEq_Type806(1).Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสประเภทเครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEq_Type806(0).enabled Then txtEq_Type806(0).SetFocus
         GoTo BEFORE_EXIT
      End If


'End If

      If Not CheckOrgFromTo(MskAddressOwner_806(0).Text, MskAddressOwner_806(1).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
         mLock.UnlockUI
         If MskAddressOwner_806(0).enabled Then MskAddressOwner_806(0).SetFocus
         GoTo BEFORE_EXIT
      End If

Validate_EMS806_807_808 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS806_807_808")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS806_807_808", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS803_804_805() As Boolean
On Error GoTo ErrHandle

   Validate_EMS803_804_805 = False
   
   If Not OptType_803(0).value And Not OptType_803(1).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "คณะอนุกรรมการพิจารณา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptType_803(0).enabled Then OptType_803(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Year(txtYear_803, True) Then
      mLock.UnlockUI
      If txtYear_803.enabled Then txtYear_803.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If OptType_803(1).value = True Then
      If Trim$(txtSequnce.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtSequnce.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not CheckNumberFloating(txtSequnce.Text, "99") Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่", " [ตัวเลขไม่เกิน 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtSequnce.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

Validate_EMS803_804_805 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS803_804_805")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS803_804_805", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS801_802() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS801_802 = False

   If Not OptType(0).value And Not OptType(1).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "แบ่งตาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptType(0).enabled Then OptType(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(MskAddressOwner(0).Text) = gConstOrgAddressFormat Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ศูนย์เครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskAddressOwner(0).enabled Then MskAddressOwner(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEq_Type(0).Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEq_Type(0).enabled Then txtEq_Type(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If MskAddressOwner(0).Text = gConstOrgAddressFormat And MskAddressOwner(1).Text = gConstOrgAddressFormat And _
      Trim$(txtEq_Type(0).Text) = "" And Trim$(txtEq_Type(1).Text) = "" Then
    
      Call GetResMsg(0, GetMsg(Require_Condition_Report), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskAddressOwner(0).enabled Then MskAddressOwner(0).SetFocus
      GoTo BEFORE_EXIT
    
   End If
   
''############################## ศูนย์เครื่องจักรกล ########################################
   If MskAddressOwner(0).Text <> gConstOrgAddressFormat Or MskAddressOwner(1).Text <> gConstOrgAddressFormat Then
      
      Index = 0   ' จาก
      If Index = 0 Then sMsg = "ศูนย์เครื่องจักรกลจาก" Else sMsg = "ศูนย์เครื่องจักรกลถึง"
         
      If Not Validate_OrgCode(MskAddressOwner(Index), txtDescAddressOwner(Index), sMsg) Then GoTo BEFORE_EXIT
      
      Index = 1  'ถึง
      If Index = 0 Then sMsg = "ศูนย์เครื่องจักรกลจาก" Else sMsg = "ศูนย์เครื่องจักรกลถึง"
      
      If MskAddressOwner(Index).Text = gConstOrgAddressFormat Then
         MskAddressOwner(Index).Text = MskAddressOwner(0).Text   ' set  ศูนย์เครื่องจักรกล จาก ให้ ถึง
         MskAddressOwner(Index).tag = MskAddressOwner(0).tag    ' set  ศูนย์เครื่องจักรกล จาก ให้ ถึง
         txtDescAddressOwner(Index).Text = txtDescAddressOwner(0).Text
         GoTo STEP_OUT_ORG
      End If
      
      If Not Validate_OrgCode(MskAddressOwner(Index), txtDescAddressOwner(Index), sMsg) Then GoTo BEFORE_EXIT
      
STEP_OUT_ORG:
      
      If val(Replace(Replace(MskAddressOwner(0).Text, "-", ""), "_", "")) > val(Replace(Replace(MskAddressOwner(1).Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องศูนย์เครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskAddressOwner(0).enabled Then MskAddressOwner(0).SetFocus
         GoTo BEFORE_EXIT
      End If

   End If


''############################## รหัสประเภทเครื่องจักรกล ########################################
   If Trim$(txtEq_Type(0).Text) <> "" Or Trim$(txtEq_Type(1).Text) <> "" Then
   
      Index = 0   ' จาก
      If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
      
      If Not Validate_EQ_TypeCode(txtEq_Type(Index), txtDescEq_Type(Index), sMsg) Then
         mLock.UnlockUI
         If txtEq_Type(Index).enabled Then txtEq_Type(Index).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      Index = 1  'ถึง
      If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
      
      If Trim$(txtEq_Type(Index).Text) = "" Then
         txtEq_Type(Index).Text = txtEq_Type(0).Text   ' set  รหัสประเภทเครื่องจักรกล จาก ให้ ถึง
         txtDescEq_Type(Index).Text = txtDescEq_Type(0).Text
         GoTo STEP_OUT_EQ_TYPE
      End If
      
      If Not Validate_EQ_TypeCode(txtEq_Type(Index), txtDescEq_Type(Index), sMsg) Then
         mLock.UnlockUI
         If txtEq_Type(Index).enabled Then txtEq_Type(Index).SetFocus
         GoTo BEFORE_EXIT
      End If
      
STEP_OUT_EQ_TYPE:
      
      If val(Replace(Replace(txtEq_Type(0).Text, "-", ""), "_", "")) > val(Replace(Replace(txtEq_Type(1).Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสประเภทเครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEq_Type(0).enabled Then txtEq_Type(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      
   End If

If OptType(3).value = True Then
 
   If Trim$(txtTimes_801.Text) = "" Then
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ครั้งที่", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtTimes_801.enabled Then txtTimes_801.SetFocus
         GoTo BEFORE_EXIT
   End If

End If


Validate_EMS801_802 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS801_802")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMS801_802", gErrhandler.LastErrMsg
End Function

Private Function Validate_OrgCode(mskOrg As MaskEdBox, txtDesc_Org As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String

Validate_OrgCode = False

   If Not isRequire Then
     If mskOrg.Text = gConstOrgAddressFormat Then
         Validate_OrgCode = True
         GoTo BEFORE_EXIT
     End If
   End If
   
   If mskOrg.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskOrg.Text, sOrgCode, sOrgSubCode)
      mskOrg.Text = sOrgCode & "-" & sOrgSubCode
   End If
   
   If Not Validate_MskOrgAddress(mskOrg, True, pCation) Then
      mLock.UnlockUI
      If mskOrg.enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(mskOrg, pCation, txtDesc_Org) Then
         mLock.UnlockUI
         If mskOrg.enabled Then mskOrg.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

Validate_OrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org_Address")
   Err.Raise gErrhandler.LastErrNo, "Validate_Org_Address", gErrhandler.LastErrMsg
End Function

Private Function Validate_EQ_TypeCode(txtEQ_TypeCode As SmartTextBox, txtDesc_EQ_TypeCode As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Validate_EQ_TypeCode = False

If Not isRequire Then
   If Trim$(txtEQ_TypeCode.Text) = "" Then
      Validate_EQ_TypeCode = True
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtEQ_TypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtEQ_TypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
   End If
End If

If Not Check_Type_machine(txtEQ_TypeCode, pCation) Then
   GoTo BEFORE_EXIT
Else
   If Not GetEQ_Type_Code(txtEQ_TypeCode, txtDesc_EQ_TypeCode, pCation) Then
      GoTo BEFORE_EXIT
   End If
End If

Validate_EQ_TypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_TypeCode")
   Err.Raise gErrhandler.LastErrNo, "Validate_EQ_TypeCode", gErrhandler.LastErrMsg
End Function

Private Function Validate_Times_No(txt_time_no As SmartTextBox, Optional isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Validate_Times_No = False
   If Not isRequire Then
      If Trim$(txt_time_no.Text) = "" Then
         Validate_Times_No = True
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txt_time_no.Text) <> "" Then
      If Not (IsNumeric(Trim$(txt_time_no.Text)) And Len(Trim$(txt_time_no.Text)) <= 2) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่", " [0-99]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   Else
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ครั้งที่", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Validate_Times_No = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Times_No")
   Err.Raise gErrhandler.LastErrNo, "Times_No", gErrhandler.LastErrMsg
End Function

Private Function Check_Type_machine(txtEqType As SmartTextBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(txtEqType.Text) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   Err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sEQ_Type As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

sEQ_Type = Trim$(txtEqType.Text)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescEqType.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME_EN")
txtDescEqType.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   If Trim$(cmdDialog.filename) <> "" Then
      txtToFile.Text = cmdDialog.filename
   End If

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

frmMain.lblScreenName.Caption = TITLE_NAME
frmMain.cStatusBar1.FormNo = SCREEN_ID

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

Private Sub SETUI()
On Error GoTo ErrHandle
Dim i As Long

 COUNT_REP = fraReport.count

 fraMain.Top = CONST_FRA_MAIN_TOP
 fraMain.left = CONST_FRA_MAIN_LEFT
 fraMain.Width = CONST_FRA_MAIN_WIDTH
 fraMain.Height = CONST_FRA_MAIN_HEIGHT
 
 fraCaption.Top = CONST_FRA_REPORT_NAME_TOP
 fraCaption.left = CONST_FRA_REPORT_NAME_LEFT
 fraCaption.Width = CONST_FRA_REPORT_NAME_WIDTH
 fraCaption.Height = CONST_FRA_REPORT_NAME_HEIGHT
 
 fraFile.Top = CONST_FRA_FILE_TOP
 fraFile.left = CONST_FRA_FILE_LEFT
 fraFile.Width = CONST_FRA_FILE_WIDTH
 fraFile.Height = CONST_FRA_FILE_HEIGHT
 
 fraPrint.Top = CONST_FRA_PRINT_TOP
 fraPrint.left = CONST_FRA_PRINT_LEFT
 fraPrint.Width = CONST_FRA_PRINT_WIDTH
 fraPrint.Height = CONST_FRA_PRINT_HEIGHT
 fraPrint.BorderStyle = 0
 
 TreeReport.Top = CONST_TREE_TOP
 TreeReport.left = CONST_TREE_LEFT
 TreeReport.Width = CONST_TREE_WIDTH
 TreeReport.Height = CONST_TREE_HEIGHT
   

 For i = 0 To COUNT_REP - 1
   fraReport(i).Top = CONST_FRA_CONDITION_TOP
   fraReport(i).left = CONST_FRA_CONDITION_LEFT
   fraReport(i).Width = CONST_FRA_CONDITION_WIDTH
   fraReport(i).Height = CONST_FRA_CONDITION_HEIGHT
   fraReport(i).Visible = False
 Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      MskMachineF802.Mask = gConstMachineMask9
   Else
      MskMachineF802.Mask = gConstMachineMask8
   End If
   
   Call InitForm_Style(Me, True, True)
   Call SETUI
   Call LoadReport
   chkToFile.enabled = False
   CmdPrint.enabled = False
   cmdToFile.enabled = False
   
   cboProductType(0).Clear
   cboProductType(0).AddItem ("ครุภัณฑ์สำนักงาน")
   cboProductType(0).AddItem ("ครุภัณฑ์สำรวจ")
   cboProductType(0).listindex = 0
   
   cboProductType(1).Clear
   cboProductType(1).AddItem ("ครุภัณฑ์สำนักงาน")
   cboProductType(1).AddItem ("ครุภัณฑ์สำรวจ")
   cboProductType(1).listindex = 0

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

Private Sub optLock_Click()
   'fraDetail.Caption = "ข้อมูลที่จะทำการ Lock เครื่องจักร"
End Sub

Private Sub optUnlock_Click()
   'fraDetail.Caption = "ข้อมูลที่จะทำการยกเลิกการ Lock เครื่องจักร"
End Sub


Private Sub LoadReport()
On Error GoTo ErrHandle

   Dim i As Long
   
   
   For i = 0 To COUNT_REP - 1
      fraReport(i).Visible = False
   Next
   fraCondition.Visible = False
   'Set Tree Name
   i = 0
   TreeReport.Nodes.Clear
   
  ' แบบฟอร์มการจำหน่ายเครื่องจักรฯ
   TreeReport.Nodes.Add , tvwFirst, "FORM", "แบบฟอร์มการจำหน่ายเครื่องจักรกล"
   With TreeReport
         '1****
         If gCurrBudgetEquipType = gConst_IN_BUDGET Then
             .Nodes.Add "FORM", tvwChild, "EMSF801", (i + 1) & ". บัญชีเครื่องจักรกล ที่ควรจำหน่าย"
            i = i + 1
            '2****
            .Nodes.Add "FORM", tvwChild, "EMSF802", (i + 1) & ". แบบฟอร์มการตรวจสภาพเครื่องจักรกล เพื่อควรจำหน่าย"
         Else
            .Nodes.Add "FORM", tvwChild, "EMSF801", (i + 1) & ". บัญชีเครื่องจักรกล ที่ควรจำหน่าย (จน.1)"
            i = i + 1
            '2****
            .Nodes.Add "FORM", tvwChild, "EMSF802", (i + 1) & ". แบบฟอร์มการตรวจสภาพเครื่องจักรกล เพื่อควรจำหน่าย (จน.2)"
         End If
' '        i = i + 1
''         '3****
''         .Nodes.Add "FORM", tvwChild, "FORM803", (i + 1) & ". หลักเกณฑ์การพิจารณาดัชนี  แบบ จน.2(จน.4)"
''         i = i + 1
''         '4****
''         .Nodes.Add "FORM", tvwChild, "FORM804", (i + 1) & ". บัญชีพัสดุอื่น ๆ ที่ควรจำหน่าย(จน.5)"
''         i = i + 1
''         '5****
''         .Nodes.Add "FORM", tvwChild, "FORM805", (i + 1) & ". รายงานการตรวจพัสดุอื่น ๆ เพื่อจำหน่าย(จน.6) "
   End With
   TreeReport.Nodes(1).Expanded = True 'แสดงทั้งหมด ของ Tree
   
   'รายงานการจำหน่ายเครื่องจักรฯ
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
         i = 0
         TreeReport.Nodes.Add , tvwFirst, "REP_EQUIP", "รายงานการจำหน่ายเครื่องจักรกล"
         With TreeReport
         
         
'               '1****
'               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR801", (i + 1) & ".บัญชีเครื่องจักรกลที่ศูนย์เครื่องจักรกลขอจำหน่าย  ประจำปีงบประมาณ"
'               i = i + 1
'
'               '2****
'               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR802", (i + 1) & ".รายงานเปรียบเทียบ ค่าเช่า,ค่าใช้จ่ายและเปอร์เซ็นต์การใช้งาน ประจำปีงบประมาณ"
'               i = i + 1
               
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR825", (i + 1) & ".รายงานเครื่องจักรกลที่ควรจำหน่ายเสนอคณะอนุกรรมการพิจารณาการจำหน่ายฯ พิจารณาเห็นชอบ/ไม่เห็นชอบ ให้จำหน่าย"
               i = i + 1
               '3 สรุปจำนวนเครื่องจักรที่ควรจำหน่ายEMSR803 - EMSR805
               .Nodes.Add "REP_EQUIP", tvwChild, "3_H", (i + 1) & ".สรุปจำนวนเครื่องจักรกลที่ควรจำหน่าย"
               i = i + 1
               '3.1 Report EMSR803
               .Nodes.Add "3_H", tvwChild, "EMSR803", i & ".1" & ".สรุปจำนวนเครื่องจักรกลที่ควรจำหน่าย  อายุงานไม่เกิน X เท่า ของอายุงานมาตรฐาน"
              
               '3.2 Report EMSR804
               .Nodes.Add "3_H", tvwChild, "EMSR804", i & ".2" & ".สรุปจำนวนเครื่องจักรกลที่ควรจำหน่าย  อายุงานเกิน X เท่า ของอายุงานมาตรฐาน"
               
               '3.3 Report EMSR805
               .Nodes.Add "3_H", tvwChild, "EMSR805", i & ".3" & ".รายงานสรุปจำนวนเครื่องจักรกลที่ควรระงับจำหน่าย"
               
               '4 สรุปจำนวนเครื่องจักรที่ควรจำหน่ายEMSR806 - EMSR808
               .Nodes.Add "REP_EQUIP", tvwChild, "4_H", (i + 1) & ".บัญชีเครื่องจักรกลที่ควรจำหน่าย ประจำปีงบประมาณ "
               i = i + 1
                  '4.1 Report EMSR806
                  .Nodes.Add "4_H", tvwChild, "EMSR806", i & ".1" & ".บัญชีเครื่องจักรกลที่มีอายุการใช้งานไม่เกิน X เท่าของอายุใช้งานมาตรฐาน"
                  '4.2 Report EMSR80
                  .Nodes.Add "4_H", tvwChild, "EMSR807", i & ".2" & ".บัญชีเครื่องจักรกลที่มีอายุการใช้งานเกิน X เท่าของอายุใช้งานมาตรฐาน"
                  '4.3 Report EMSR808
                  .Nodes.Add "4_H", tvwChild, "EMSR808", i & ".3" & ".บัญชีเครื่องจักรกลที่ระงับจำหน่าย"
                
               '5 รายงานสรุปจำนวนเครื่องจักรที่อนุมัติแทงจำหน่าย / ระงับจำหน่าย EMSR809 - EMSR811
               .Nodes.Add "REP_EQUIP", tvwChild, "5_H", (i + 1) & ".รายงานสรุปจำนวนเครื่องจักรกลที่อนุมัติจำหน่าย / ระงับจำหน่าย"
               i = i + 1
                  '5.1 Report EMSR809
                  .Nodes.Add "5_H", tvwChild, "EMSR809", i & ".1" & ".รายงานสรุปจำนวนเครื่องจักรกลที่อนุมัติจำหน่าย  ไม่เกิน X เท่า ของอายุงานมาตรฐาน"
                  '5.2 Report EMSR810
                  .Nodes.Add "5_H", tvwChild, "EMSR810", i & ".2" & ".รายงานสรุปจำนวนเครื่องจักรกลที่อนุมัติจำหน่าย  เกิน X เท่า ของอายุงานมาตรฐาน"
                  '5.3 Report EMSR811
                  .Nodes.Add "5_H", tvwChild, "EMSR811", i & ".3" & ".รายงานสรุปจำนวนเครื่องจักรกลที่ระงับจำหน่าย"
              
              '6 รายงานสรุปจำนวนเครื่องจักรที่อนุมัติแทงจำหน่าย / ระงับจำหน่าย EMSR812 - EMSR814
               .Nodes.Add "REP_EQUIP", tvwChild, "6_H", (i + 1) & ".บัญชีรายละเอียดเครื่องจักรกลที่อนุมัติจำหน่าย / ระงับจำหน่าย"
               i = i + 1
                  '6.1 Report EMSR812 บัญชีรายละเอียดเครื่องจักรกลขออนุมัติจำหน่ายจากคณะกรรมการบริหารฯ (ไม่เกิน X เท่า)
                  .Nodes.Add "6_H", tvwChild, "EMSR812", i & ".1" & ".รายละเอียดเครื่องจักรกลที่ได้รับอนุมัติจำหน่าย"
               
                  '6.2 Report EMSR813 บัญชีรายละเอียดเครื่องจักรกลได้รับอนุมัติแทงจำหน่ายจาก อธิบดีกรมทางหลวง (เกิน X เท่า)
                  '.Nodes.Add "6_H", tvwChild, "EMSR813", i & ".2" & ".รายละเอียดเครื่องจักรกลได้รับอนุมัติจำหน่ายจาก อธิบดีกรมทางหลวง (เกิน X เท่า)"
               
                  '6.3 Report EMSR814 บัญชีรายละเอียดเครื่องจักรที่ระงับจำหน่าย
                  .Nodes.Add "6_H", tvwChild, "EMSR814", i & ".2" & ".รายละเอียดเครื่องจักรกลที่ระงับจำหน่าย"
               
               
               '7 Report EMSR815
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR815", (i + 1) & ".รายงานความคืบหน้าในการแทงจำหน่ายเครื่องจักรกล"
               i = i + 1
               
               '19***
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR819", (i + 1) & ".รายงานสรุปผลการจำหน่ายเครื่องจักรกลและวิธีการจำหน่ายเครื่องจักรกล"
               i = i + 1
               
               '20***
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR821", (i + 1) & ".รายงานผลการขายทอดตลาด"
               i = i + 1
               
               '21***
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR823", (i + 1) & ".รายงานผลการดำเนินการขายทอดตลาด"
               i = i + 1
               
               ''add new 01-10-2553
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR826", (i + 1) & ".รายงานเครื่องจักรกลที่เห็นควรจำหน่ายในการตรวจสอบครุภัณฑ์ประจำปี ที่ยังไม่ทำบัญชีเครื่องจักรกลที่ควรจำหน่าย (จน.1)"
               i = i + 1
               
               '22***
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR827", (i + 1) & ".รายงานเครื่องจักรกลที่อนุมัติจำหน่าย ที่ยังไม่ดำเนินการขายทอดตลาด"
               i = i + 1
               
               '23***
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR828", (i + 1) & ".รายงานสรุปจำนวนเครื่องจักรกลที่อนุมัติจำหน่าย ที่ยังไม่ดำเนินการขายทอดตลาด"
               i = i + 1
               
               '24***
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR829", (i + 1) & ".รายงานเครื่องจักรกลที่ควรจำหน่าย จากการที่ได้รับเครื่องจักรกลใหม่ทดแทนแล้ว"
               i = i + 1
               
               '25***
               .Nodes.Add "REP_EQUIP", tvwChild, "EMSR830", (i + 1) & ".รายงานสรุปเครื่องจักรกลที่เสนอให้พิจารณาในการประชุมคณะกรรมการพิจารณาการจำหน่ายฯ"
               i = i + 1
               
         End With
         TreeReport.Nodes(1).Expanded = True   'แสดงทั้งหมด ของ Tree
   ElseIf gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
   
      i = 0
      TreeReport.Nodes.Add , tvwFirst, "REP_EQUIP_F", "รายงานการจำหน่ายเครื่องจักรกล"
      With TreeReport
               '16 Report EMSR816
               .Nodes.Add "REP_EQUIP_F", tvwChild, "EMSR816", (i + 1) & ".บัญชีเครื่องจักรกลที่ควรจำหน่าย / ควรระงับ นอกเงินทุนหมุนเวียน"
               i = i + 1
               
               '17****
               .Nodes.Add "REP_EQUIP_F", tvwChild, "EMSR817", (i + 1) & ".บัญชีเครื่องจักรกลที่อนุมัติจำหน่าย / ระงับ นอกเงินทุนหมุนเวียน"
               i = i + 1
               
               .Nodes.Add "REP_EQUIP_F", tvwChild, "EMSR820", (i + 1) & ".รายงานสรุปผลการจำหน่ายเครื่องจักรกลและวิธีการจำหน่ายเครื่องจักรกล"
               i = i + 1
               
               .Nodes.Add "REP_EQUIP_F", tvwChild, "EMSR822", (i + 1) & ".รายงานผลการขายทอดตลาด"
               i = i + 1
               
               .Nodes.Add "REP_EQUIP_F", tvwChild, "EMSR823", (i + 1) & ".รายงานผลการดำเนินการขายทอดตลาด"
               i = i + 1
               
         End With
   End If
         TreeReport.Nodes(3).Expanded = True   'แสดงทั้งหมด ของ Tree
   
   'รายงานการจำหน่ายพัสดุอื่นๆ
   i = 0
   TreeReport.Nodes.Add , tvwFirst, "REP_PART", "รายงานการจำหน่ายวัสดุเครื่องจักรกล"
   With TreeReport
   
         '1****
         .Nodes.Add "REP_PART", tvwChild, "EMSR818", (i + 1) & ".รายงาน ความคืบหน้าของบัญชีวัสดุเครื่องจักรกล ที่ควรจำหน่าย"
         i = i + 1
         
         .Nodes.Add "REP_PART", tvwChild, "EMSR824", (i + 1) & ".รายงานผลการดำเนินการขายทอดตลาด"
         i = i + 1
         
   End With

   
   If gCurrBudgetEquipType = "F" Then
      TreeReport.Nodes(4).Expanded = True
      TreeReport.Nodes(30).Expanded = True
   ElseIf gCurrBudgetEquipType = "B" Then
      TreeReport.Nodes(4).Expanded = True
      TreeReport.Nodes(10).Expanded = True
   End If
   
   'รายงานการจำหน่ายครุภัณฑ์สำนักงาน
   i = 0
   TreeReport.Nodes.Add , tvwFirst, "OF_PART", "รายงานการจำหน่ายครุภัณฑ์"
   With TreeReport
   
         '1****
         .Nodes.Add "OF_PART", tvwChild, "EMSRD01", (i + 1) & ".รายงาน ความคืบหน้าของบัญชีครุภัณฑ์ ที่ควรจำหน่าย"
         i = i + 1
         
         .Nodes.Add "OF_PART", tvwChild, "EMSRD02", (i + 1) & ".รายงานผลการดำเนินการขายทอดตลาด"
         i = i + 1
         
   End With
    If gCurrBudgetEquipType = "F" Then
      TreeReport.Nodes(5).Expanded = True
      TreeReport.Nodes(33).Expanded = True
   ElseIf gCurrBudgetEquipType = "B" Then
      TreeReport.Nodes(5).Expanded = True
      TreeReport.Nodes(13).Expanded = True
   End If
   
   
   
  Call SetTreePermission(mOBJECT_CODE, TreeReport, gCurrBudgetEquipType)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   Err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub MskAddressOwner_806_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescAddressOwner_806(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_806_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_806_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddressOwner_806(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_806_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_806_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim sMsg As String
If Index = 0 Then
   sMsg = "ศูนย์เครื่องจักรกลจาก"
Else
   sMsg = "ศูนย์เครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If MskAddressOwner_806(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddressOwner_806(Index), sMsg, txtDescAddressOwner_806(Index)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_806_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_818_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescAddressOwner_818(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_818_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_818_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddressOwner_818(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_818_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_818_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim sMsg As String
If Index = 0 Then
   sMsg = "ศูนย์เครื่องจักรกลจาก"
Else
   sMsg = "ศูนย์เครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If MskAddressOwner_818(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddressOwner_818(Index), sMsg, txtDescAddressOwner_818(Index)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_818_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescAddressOwner(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddressOwner(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressOwner_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim sMsg As String
If Index = 0 Then
   sMsg = "ศูนย์เครื่องจักรกลจาก"
Else
   sMsg = "ศูนย์เครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If MskAddressOwner(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddressOwner(Index), sMsg, txtDescAddressOwner(Index)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressOwner_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub mskDate_812_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(mskDate_812)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_812_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub mskDate_817_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate_817)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_817_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_821_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate_821(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_821_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_823_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate_823(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_823_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachineF802_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
 Dim sFormat As String
 If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
    sFormat = gConstMachineFormat9
 Else 'นอกเงินทุน
    sFormat = gConstMachineFormat8
 End If
   
If KeyCode = vbKeyReturn Then
   If MskMachineF802.Text <> sFormat Then
      If Not Validate_MskMachine(MskMachineF802, False, "หมายเลขเครื่องจักรกล") Then
         GoTo BEFORE_EXIT
      Else
         If Not GetMachine_No Then
            mLock.UnlockUI
            MskMachineF802.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskMachineF802_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetMachine_No() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sDoh_No As String
Dim sYear As String
Dim sMsgThai As String
Dim sFlag As String

GetMachine_No = False

'sDoh_No = Trim$(Replace(MskMachineF802.Text, "-", ""))
'sYear = Trim$(txtYear.Text)
'If optDailyYear.Value = True Then sFlag = "Y" Else sFlag = "N"
'
'pSASD = gSASc.SASDAlloc
'If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "JN1") Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", sFlag) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'
'mServiceName = "E8_GetEquip"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
'
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) = RET_DATA_NOT_FOUND Then
'   txtMachineDesc.Text = ""
'   txtPrice.Text = ""
'   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " หมายเลขเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   'Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " หมายเลขเครื่องจักรกลในศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION) splerk modify 07/07/2547
'   GoTo BEFORE_EXIT
'ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
'   sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
'   Call GetResMsg(0, GetMsg(Invalid_Data, , sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) = 21000 Then
'   sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
'   If Not MsgCheck_DohNo(MskMachine.Text, sMsgThai) Then
'      GoTo BEFORE_EXIT
'   End If
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
'
'pData(0) = SASDGetValue(gSASc, rcode, "DOH_ID")
'pData(1) = SASDGetValue(gSASc, rcode, "DOH_NAME")
'pData(2) = SASDGetValue(gSASc, rcode, "COST")
'
'MskMachine.Tag = Trim$(pData(0))
'txtMachineDesc.Text = pData(1)
'txtPrice.Text = Format_Number(pData(2), 2, True)

GetMachine_No = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMachine_No")
   Err.Raise gErrhandler.LastErrNo, "GetMachine_No", gErrhandler.LastErrMsg
End Function

Private Sub mskOrg_812_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrgDesc_812(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_812_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_812_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg_812(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_812_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_812_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim sMsg As String
   If Index = 0 Then
      sMsg = "ศูนย์เครื่องจักรกลจาก"
   Else
      sMsg = "ศูนย์เครื่องจักรกลถึง"
   End If
   
   If KeyCode = vbKeyReturn Then
      If mskOrg_812(Index).Text <> gConstOrgAddressFormat Then
         If Not GetOrg_ID(mskOrg_812(Index), sMsg, txtOrgDesc_812(Index)) Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_812_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_816_Change(Index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_816(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_816_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_816_GotFocus(Index As Integer)
On Error GoTo ErrHandle
Call SetHighLightMaskEdBox(mskOrg_816(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_816_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_816_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

If Index = 0 Then
   sMsg = "ศูนย์เครื่องจักรกลจาก"
Else
   sMsg = "ศูนย์เครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If mskOrg_816(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg_816(Index), sMsg, txtOrgDesc_816(Index)) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_816_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_819_Change(Index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_819(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_819_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub mskOrg_819_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_819(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_819_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_819_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim sMsg As String
If Index = 0 Then
   sMsg = "ศูนย์เครื่องจักรกลจาก"
Else
   sMsg = "ศูนย์เครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If mskOrg_819(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg_819(Index), sMsg, txtOrgDesc_819(Index)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_819_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub mskOrg_821_Change(Index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_821(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_821_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub mskOrg_821_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_821(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_821_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_821_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim sMsg As String
If Index = 0 Then
   sMsg = "ศูนย์เครื่องจักรกลจาก"
Else
   sMsg = "ศูนย์เครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If mskOrg_821(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg_821(Index), sMsg, txtOrgDesc_821(Index)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_821_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_823_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrgDesc_823(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_823_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub mskOrg_823_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_823(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_823_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_823_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim sMsg As String
   If Index = 0 Then
      sMsg = "ศูนย์เครื่องจักรกลจาก"
   Else
      sMsg = "ศูนย์เครื่องจักรกลถึง"
   End If
   
   If KeyCode = vbKeyReturn Then
      If mskOrg_823(Index).Text <> gConstOrgAddressFormat Then
         If Not GetOrg_ID(mskOrg_823(Index), sMsg, txtOrgDesc_823(Index)) Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_823_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgJN1_Change()
On Error GoTo ErrHandle

txtDescAddressOwnerJN1.Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgJN1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub MskOrgJN1_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskOrgJN1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgJN1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgJN1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

'If Index = 0 Then
'   sMsg = "ศูนย์เครื่องจักรกลจาก"
'Else
'   sMsg = "ศูนย์เครื่องจักรกลถึง"
'End If

If KeyCode = vbKeyReturn Then
   If MskOrgJN1.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskOrgJN1, sMsg, txtDescAddressOwnerJN1) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgJN1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgJN2_Change()
On Error GoTo ErrHandle

txtDescAddressOwnerJN2.Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgJN2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgJN2_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskOrgJN2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgJN2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgJN2_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

'If Index = 0 Then
'   sMsg = "ศูนย์เครื่องจักรกลจาก"
'Else
'   sMsg = "ศูนย์เครื่องจักรกลถึง"
'End If

If KeyCode = vbKeyReturn Then
   If MskOrgJN2.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskOrgJN2, sMsg, txtDescAddressOwnerJN2) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgJN2_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptType_803_Click(Index As Integer)
On Error GoTo ErrHandle
   
   If OptType_803(0).value = True Then
      Label7.Visible = False
      txtSequnce.Visible = False
   ElseIf OptType_803(1).value = True Then
      Label7.Visible = True
      txtSequnce.Visible = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptType_803_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptType_806_Click(Index As Integer)
On Error GoTo ErrHandle

   If OptType_806(2).value = True Then
      Label17.Visible = False
      txtSeq_806.Visible = False
   ElseIf OptType_806(3).value = True Then
      Label17.Visible = True
      txtSeq_806.Visible = True
   End If
   
   txtSeq_806.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptType_806_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub OptType_Click(Index As Integer)
If Index = 3 Then
   lblTimes.Visible = True
   txtTimes_801.Visible = True
  lblTimes.ForeColor = &HFF0000
  txtTimes_801.SetFocus
ElseIf Index = 2 Then
   lblTimes.Visible = False
   txtTimes_801.Visible = False
   txtYear.SetFocus
End If
End Sub

Private Sub treeReport_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call TreeReportClick
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub ClearCondition()
'         For Each UI In Controls
'            If TypeOf UI Is SmartTextBox Then
'               UI.Text = ""
'               UI.tag = ""
'            ElseIf TypeOf UI Is OptionButton Then
'               UI.value = False
'            ElseIf TypeOf UI Is MaskEdBox Then
'               UI.enabled = False
'               If UI.Name = mskDate.Name Then
'                  UI.Text = "__/__/____"
'               ElseIf UI.Name = MskMachine.Name Then
'                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
'                     UI.Text = gConstMachineFormat9
'                  Else ' นอกเงินทุน
'                     UI.Text = gConstMachineFormat8
'                  End If
'                  UI.tag = ""
'               End If
'            ElseIf TypeOf UI Is CommandButton Then
'               If UI.Name = cmdExit.Name Then
'                  UI.enabled = True
'               ElseIf UI.Name = cmdAdd.Name Or UI.Name = cmdSearch.Name Then
'                  UI.enabled = cBoolTag(UI.tag)  'True
'               ElseIf UI.Name = "cmdFind" Then
'                  If UI.Index = 1 Then
'                     UI.enabled = cBoolTag(UI.tag) ' True
'                  Else
'                     UI.enabled = False
'                  End If
'               Else
'                  UI.enabled = False
'               End If
''PENG 26/11/2553 CBOSELECT COMMITTEE
'            ElseIf TypeOf UI Is ComboSelect Then
'                  UI.enabled = False
'                  UI.Locked = True
'                  UI.Text = sBlank
'            End If
'         Next
'End Sub

Private Sub ClearInput()
On Error GoTo ErrHandle

   txtReportName.Text = ""
   
   If mTreeSelectedKey <> "EMSF801" Then
      MskOrgJN1.Text = "___-__"
      txtDescAddressOwnerJN1.Text = ""
      txtJN1.Text = ""
   End If
 
   If mTreeSelectedKey <> "EMSF802" Then
      MskOrgJN2.Text = "___-__"
      txtDescAddressOwnerJN2.Text = ""
      txtJN2.Text = ""
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         MskMachineF802.Text = gConstMachineFormat9
      Else ' นอกเงินทุน
         MskMachineF802.Text = gConstMachineFormat8
      End If
   End If
 
   If mTreeSelectedKey <> "EMSR801" Then
         txtYear.Text = ""
         MskAddressOwner(0).Text = "___-__"
         MskAddressOwner(1).Text = "___-__"
         txtEq_Type(0).Text = ""
         txtEq_Type(1).Text = ""
         txtTimes_801.Text = ""
         
   End If
   If mTreeSelectedKey <> "EMSR802" Then
         txtYear.Text = ""
         MskAddressOwner(0).Text = "___-__"
         MskAddressOwner(1).Text = "___-__"
         txtEq_Type(0).Text = ""
         txtEq_Type(1).Text = ""
         txtTimes_801.Text = ""
   End If
   If mTreeSelectedKey <> "EMSR803" Then
         txtYear_803.Text = ""
         txtSequnce.Text = ""
   End If
   If mTreeSelectedKey <> "EMSR804" Then
         txtYear_803.Text = ""
         txtSequnce.Text = ""
   End If
   If mTreeSelectedKey <> "EMSR805" Then
         txtYear_803.Text = ""
         txtSequnce.Text = ""
   End If
   If mTreeSelectedKey <> "EMSR806" Then
         txtSeq_806.Text = ""
         txtYear_806.Text = ""
         MskAddressOwner_806(0).tag = ""
         MskAddressOwner_806(1).tag = ""
         MskAddressOwner_806(0).Text = "___-__"
         MskAddressOwner_806(1).Text = "___-__"
         txtDescAddressOwner_806(0).Text = ""
         txtDescAddressOwner_806(1).Text = ""
         txtEq_Type806(0).Text = ""
         txtEq_Type806(1).Text = ""
         txtDescEq_Type806(0).Text = ""
         txtDescEq_Type806(1).Text = ""
         OptType_806(0).value = True
   End If
   If mTreeSelectedKey <> "EMSR807" Then
         txtSeq_806.Text = ""
         txtYear_806.Text = ""
         MskAddressOwner_806(0).tag = ""
         MskAddressOwner_806(1).tag = ""
         MskAddressOwner_806(0).Text = "___-__"
         MskAddressOwner_806(1).Text = "___-__"
         txtDescAddressOwner_806(0).Text = ""
         txtDescAddressOwner_806(1).Text = ""
         txtEq_Type806(0).Text = ""
         txtEq_Type806(1).Text = ""
         txtDescEq_Type806(0).Text = ""
         txtDescEq_Type806(1).Text = ""
         OptType_806(0).value = True
   End If
   If mTreeSelectedKey <> "EMSR808" Then
         txtSeq_806.Text = ""
         txtYear_806.Text = ""
         MskAddressOwner_806(0).tag = ""
         MskAddressOwner_806(1).tag = ""
         MskAddressOwner_806(0).Text = "___-__"
         MskAddressOwner_806(1).Text = "___-__"
         txtDescAddressOwner_806(0).Text = ""
         txtDescAddressOwner_806(1).Text = ""
         txtEq_Type806(0).Text = ""
         txtEq_Type806(1).Text = ""
         txtDescEq_Type806(0).Text = ""
         txtDescEq_Type806(1).Text = ""
         OptType_806(0).value = True
   End If
   If mTreeSelectedKey <> "EMSR809" Then
         txtYear_809.Text = ""
         txtSeq_809.Text = ""
         mskDate.Text = "__/__/____"
   End If
   If mTreeSelectedKey <> "EMSR810" Then
         txtYear_809.Text = ""
         txtSeq_809.Text = ""
         mskDate.Text = "__/__/____"
   End If
   If mTreeSelectedKey <> "EMSR811" Then
         txtYear_809.Text = ""
         txtSeq_809.Text = ""
         mskDate.Text = "__/__/____"
   End If
         
   
   If mTreeSelectedKey <> "EMSR812" Then
         txtSeq_812.Text = ""
         txtYear_812.Text = ""
         txtEq_Type812(0).Text = ""
         txtEq_Type812(1).Text = ""
         txtDescEq_Type812(0).Text = ""
         txtDescEq_Type812(1).Text = ""
         mskOrg_812(0).Text = "___-__"
         mskOrg_812(1).Text = "___-__"
         txtOrgDesc_812(0).Text = ""
         txtOrgDesc_812(1).Text = ""
         mskDate_812.Text = "__/__/____"
   End If
   If mTreeSelectedKey <> "EMSR813" Then
         txtSeq_812.Text = ""
         txtYear_812.Text = ""
         txtEq_Type812(0).Text = ""
         txtEq_Type812(1).Text = ""
         txtDescEq_Type812(0).Text = ""
         txtDescEq_Type812(1).Text = ""
         mskOrg_812(0).Text = "___-__"
         mskOrg_812(1).Text = "___-__"
         txtOrgDesc_812(0).Text = ""
         txtOrgDesc_812(1).Text = ""
         mskDate_812.Text = "__/__/____"
   End If
   If mTreeSelectedKey <> "EMSR814" Then
         txtSeq_812.Text = ""
         txtYear_812.Text = ""
         txtEq_Type812(0).Text = ""
         txtEq_Type812(1).Text = ""
         txtDescEq_Type812(0).Text = ""
         txtDescEq_Type812(1).Text = ""
         mskOrg_812(0).Text = "___-__"
         mskOrg_812(1).Text = "___-__"
         txtOrgDesc_812(0).Text = ""
         txtOrgDesc_812(1).Text = ""
         mskDate_812.Text = "__/__/____"
   End If
   If mTreeSelectedKey <> "EMSR815" Then
         txtYear_815.Text = ""
         mskOrg_812(3).Text = "___-__"
         mskOrg_812(2).Text = "___-__"
         txtOrgDesc_812(3).Text = ""
         txtOrgDesc_812(2).Text = ""
   End If
   If mTreeSelectedKey <> "EMSR816" Then
         txtYear_816.Text = ""
         txtSeq_816.Text = ""
         mskOrg_816(0).Text = "___-__"
         mskOrg_816(1).Text = "___-__"
         txtOrgDesc_816(0).Text = ""
         txtOrgDesc_816(1).Text = ""
         txtEq_816(0).Text = ""
         txtEq_816(1).Text = ""
         txtEqDesc_816(0).Text = ""
         txtEqDesc_816(1).Text = ""
   End If
   If mTreeSelectedKey <> "EMSR817" Then
         txtYear_816.Text = ""
         txtSeq_816.Text = ""
         mskOrg_816(0).Text = "___-__"
         mskOrg_816(1).Text = "___-__"
         txtOrgDesc_816(0).Text = ""
         txtOrgDesc_816(1).Text = ""
         txtEq_816(0).Text = ""
         txtEq_816(1).Text = ""
         txtEqDesc_816(0).Text = ""
         txtEqDesc_816(1).Text = ""
         mskDate_817.Text = "__/__/____"
   End If
   If mTreeSelectedKey <> "EMSR818" Then
         txtYear_818.Text = ""
         MskAddressOwner_818(0).Text = "___-__"
         MskAddressOwner_818(1).Text = "___-__"
   End If
   
   If mTreeSelectedKey <> "EMSR819" Then
         txtyear_819.Text = ""
         txtSeq_819.Text = ""
         mskOrg_819(0).Text = "___-__"
         mskOrg_819(1).Text = "___-__"
         txtOrgDesc_819(0).Text = ""
         txtOrgDesc_819(1).Text = ""
         txtEq_819(0).Text = ""
         txtEq_819(1).Text = ""
         txtEqDesc_819(0).Text = ""
         txtEqDesc_819(1).Text = ""
         
   End If
   If mTreeSelectedKey <> "EMSR820" Then
         txtyear_819.Text = ""
         txtSeq_819.Text = ""
         mskOrg_819(0).Text = "___-__"
         mskOrg_819(1).Text = "___-__"
         txtOrgDesc_819(0).Text = ""
         txtOrgDesc_819(1).Text = ""
         mskOrg_819(0).Text = "___-__"
         mskOrg_819(1).Text = "___-__"
         txtEq_819(0).Text = ""
         txtEq_819(1).Text = ""
   End If
   If mTreeSelectedKey <> "EMSR821" Then
         mskDate_821(0).Text = "__/__/____"
         mskDate_821(1).Text = "__/__/____"
         mskOrg_821(0).Text = "___-__"
         mskOrg_821(1).Text = "___-__"
         txtOrgDesc_821(0).Text = ""
         txtOrgDesc_821(1).Text = ""
         txtEq_821(0).Text = ""
         txtEq_821(1).Text = ""
         txtEqDesc_821(0).Text = ""
         txtEqDesc_821(1).Text = ""
   End If
   If mTreeSelectedKey <> "EMSR822" Then
         mskDate_821(0).Text = "__/__/____"
         mskDate_821(1).Text = "__/__/____"
         mskOrg_821(0).Text = "___-__"
         mskOrg_821(1).Text = "___-__"
         txtOrgDesc_821(0).Text = ""
         txtOrgDesc_821(1).Text = ""
         txtEq_821(0).Text = ""
         txtEq_821(1).Text = ""
         txtEqDesc_821(0).Text = ""
         txtEqDesc_821(1).Text = ""
   End If
   
   If mTreeSelectedKey <> "EMSR823" Then
      txtYear_823.Text = ""
      mskDate_823(0).Text = "__/__/____"
      mskDate_823(1).Text = "__/__/____"
      txtEq_Type823(0).Text = ""
      txtEq_Type823(1).Text = ""
      txtDescEq_Type823(0).Text = ""
      txtDescEq_Type823(1).Text = ""
      mskOrg_823(0).Text = "___-__"
      mskOrg_823(1).Text = "___-__"
      txtOrgDesc_823(0).Text = ""
      txtOrgDesc_823(1).Text = ""
   End If
   
   If mTreeSelectedKey <> "EMSR824" Then
      txtYear_823.Text = ""
      mskDate_823(0).Text = "__/__/____"
      mskDate_823(1).Text = "__/__/____"
      txtEq_Type823(0).Text = ""
      txtEq_Type823(1).Text = ""
      txtDescEq_Type823(0).Text = ""
      txtDescEq_Type823(1).Text = ""
      mskOrg_823(0).Text = "___-__"
      mskOrg_823(1).Text = "___-__"
      txtOrgDesc_823(0).Text = ""
      txtOrgDesc_823(1).Text = ""
   End If
   
   If mTreeSelectedKey = "EMSR825" Then
      txtBudgetYear.Text = ""
      txtTimeNo.Text = ""
      mskOrg_819(4).Text = "___-__"
      mskOrg_819(5).Text = "___-__"
      txtOrgDesc_819(4).Text = ""
      txtOrgDesc_819(5).Text = ""
      txtEq_819(4).Text = ""
      txtEq_819(5).Text = ""
      txtEqDesc_819(4).Text = ""
      txtEqDesc_819(5).Text = ""
'      OptType_825(0).value = True
   End If
   
   If mTreeSelectedKey = "EMSR827" Then
      txtBudgetYear.Text = ""
      txtTimeNo.Text = ""
      mskOrg_819(4).Text = "___-__"
      mskOrg_819(5).Text = "___-__"
      txtOrgDesc_819(4).Text = ""
      txtOrgDesc_819(5).Text = ""
      txtEq_819(4).Text = ""
      txtEq_819(5).Text = ""
      txtEqDesc_819(4).Text = ""
      txtEqDesc_819(5).Text = ""
'      OptType_825(0).value = True
   End If
   
   If mTreeSelectedKey = "EMSR828" Then
      txtBudgetYear.Text = ""
      txtTimeNo.Text = ""
      mskOrg_819(4).Text = "___-__"
      mskOrg_819(5).Text = "___-__"
      txtOrgDesc_819(4).Text = ""
      txtOrgDesc_819(5).Text = ""
      txtEq_819(4).Text = ""
      txtEq_819(5).Text = ""
      txtEqDesc_819(4).Text = ""
      txtEqDesc_819(5).Text = ""
'      OptType_825(0).value = True
   End If
   
   If mTreeSelectedKey = "EMSR829" Then
      txtBudgetYear.Text = ""
      txtTimeNo.Text = ""
      mskOrg_819(4).Text = "___-__"
      mskOrg_819(5).Text = "___-__"
      txtOrgDesc_819(4).Text = ""
      txtOrgDesc_819(5).Text = ""
      txtEq_819(4).Text = ""
      txtEq_819(5).Text = ""
      txtEqDesc_819(4).Text = ""
      txtEqDesc_819(5).Text = ""
'      OptType_825(0).value = True
   End If
   
   
   If mTreeSelectedKey = "EMSR826" Then
      txtBudgetYear826.Text = ""
      mskOrg_819(3).Text = "___-__"
      mskOrg_819(2).Text = "___-__"
      txtOrgDesc_819(3).Text = ""
      txtOrgDesc_819(2).Text = ""
      txtEq_819(3).Text = ""
      txtEq_819(2).Text = ""
      txtEqDesc_819(3).Text = ""
      txtEqDesc_819(2).Text = ""
   End If
   
   If mTreeSelectedKey = "EMSR830" Then
      txtBudgetYear830.Text = ""
      txtTimeNo830.Text = ""
      txtEq_819(7).Text = ""
      txtEq_819(6).Text = ""
      txtEqDesc_819(7).Text = ""
      txtEqDesc_819(6).Text = ""
   End If
   
   If mTreeSelectedKey <> "EMSRD01" Then
         txtYear_818.Text = ""
         MskAddressOwner_818(0).Text = "___-__"
         MskAddressOwner_818(1).Text = "___-__"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearInput")
   Err.Raise gErrhandler.LastErrNo, "ClearInput", gErrhandler.LastErrMsg
End Sub

'Private Function DebugFindTabIndex() As Integer
'   Dim obj As control
'
'   For Each obj In Me
'      If obj.TabIndex > 85 And obj.TabIndex < 365 And obj.Visible = True Then
'         MsgBox ("That Obj is [X,Y]: " & obj.Left & obj.Top)
'      End If
'   Next obj
'End Function

Private Sub TreeReportClick()
On Error GoTo ErrHandle
Dim i As Integer
Dim ReportName As String
     
    chkToFile.value = CHK_FALSE
    txtToFile.Text = ""

    CmdPrint.enabled = cBoolTag(TreeReport.SelectedItem.tag)
    cmdPim.enabled = cBoolTag(TreeReport.SelectedItem.tag)
    chkToFile.enabled = cBoolTag(TreeReport.SelectedItem.tag)
   
    If cBoolTag(TreeReport.SelectedItem.tag) Then
      cmdToFile.enabled = False
    Else
      cmdToFile.enabled = False
    End If
    
   'ซ่อน
   fraCondition.Visible = False
   For i = 0 To COUNT_REP - 1
      fraReport(i).Top = CONST_FRA_CONDITION_TOP
      fraReport(i).Visible = False
      fraReport(i).Caption = "เงื่อนไขการออกรายงาน"
   Next
  
   Call ClearInput
   
   If Mid$(TreeReport.SelectedItem.Key, 1, 3) = "EMS" Then
      ReportName = TreeReport.Nodes.Item(TreeReport.SelectedItem.Index).Text & "(" & TreeReport.SelectedItem.Key & ")"
   Else
      ReportName = TreeReport.Nodes.Item(TreeReport.SelectedItem.Index).Text
   End If
   txtReportName.Text = ReportName
   
   
   mTreeSelectedKey = TreeReport.SelectedItem.Key
   
   
   'Set Screen Report
'   Select Case TreeReport.SelectedItem.Key

   Select Case mTreeSelectedKey
      Case "EMSR801", "EMSR802"
      '====
'      txtYear.TabIndex = 0: txtTimes_801.TabIndex = 1: MskAddressOwner(0).TabIndex = 2: MskAddressOwner(1).TabIndex = 3
'      txtEq_Type(0).TabIndex = 4: txtEq_Type(1).TabIndex = 5
      
      '====
      'บัญชีเครื่องจักรที่ศูนย์เครื่องจักรกลขอจำหน่าย  ประจำปีงบประมาณ
      'รายงานเปรียบเทียบ ค่าเช่า,ค่าใช้จ่ายและเปอร์เซ็นต์การใช้งาน ประจำปีงบประมาณี
         fraReport(0).Visible = True
         Call fraReport(1).ZOrder(0)
         'chkToFile.Enabled = True
         mLock.UnlockUI
         
         txtYear.SetFocus
         'chkToFile.Value = CHK_FALSE
         mLock.lockUI
         'txtToFile.Text = ""
             
      Case "EMSR803", "EMSR804", "EMSR805"
         fraReport(1).Visible = True
         Call fraReport(1).ZOrder(0)
         Call OptType_803_Click(0)
         'Label803.Caption = "สรุปจำนวนเครื่องจักรกลฯที่ควรจำหน่าย อายุไม่เกิน X เท่า ของอายุงานมาตรฐาน"
'         OptType_803(0).TabIndex = 0: OptType_803(1).TabIndex = 1
'         txtYear_803.TabIndex = 2: txtSequnce.TabIndex = 3:
         
         mLock.UnlockUI: txtYear_803.SetFocus
               
         txtYear_803.Text = gUser.Default_Budget_Year
         mskOrg_803(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_803(0).Text = gUser.Org_Name
     '--
      Case "EMSR809"
         fraReport(2).Visible = True
         Call fraReport(2).ZOrder(0)
         'Label809.Caption = "รายงานสรุปจำนวนเครื่องจักรกลฯที่อนุมัติแทงจำหน่าย ไม่เกิน X เท่า ของอายุงานมาตรฐาน"
'         mskDate.TabIndex = 0: txtYear_809.TabIndex = 1: txtSeq_809.TabIndex = 2:
         
         mLock.UnlockUI: mskDate.SetFocus
                  
         txtYear_809.Text = gUser.Default_Budget_Year
         
      Case "EMSR810"
         fraReport(2).Visible = True
         Call fraReport(2).ZOrder(0)
         'Label809.Caption = "รายงานสรุปจำนวนเครื่องจักรกลฯที่อนุมัติแทงจำหน่าย เกิน X เท่า ของอายุงานมาตรฐาน"
'         mskDate.TabIndex = 0: txtYear_809.TabIndex = 1: txtSeq_809.TabIndex = 2:
         
         mLock.UnlockUI: mskDate.SetFocus
                  
         txtYear_809.Text = gUser.Default_Budget_Year
         
      Case "EMSR811"
         fraReport(2).Visible = True
         Call fraReport(2).ZOrder(0)
         'Label809.Caption = "รายงานสรุปจำนวนเครื่องจักรกลฯที่ ระงับจำหน่าย"
'         mskDate.TabIndex = 0: txtYear_809.TabIndex = 1: txtSeq_809.TabIndex = 2:
         
         mLock.UnlockUI: mskDate.SetFocus
                  
         txtYear_809.Text = gUser.Default_Budget_Year
      '--
      Case "EMSR806"
         fraReport(3).Visible = True
         Call fraReport(3).ZOrder(0)
         'Label806.Caption = "บัญชีเครื่องจักรกลฯ ที่มีอายุใช้งานเกินอายุมาตรฐานที่กำหนดไม่เกิน X เท่า"
         OptType_806(2).value = True
         Call OptType_806_Click(2)
         OptType_806(0).value = True:
         
         Frame5(4).Caption = "คณะอนุกรรมการพิจารณา"
         OptType_806(2).Caption = "ก่อนคณะอนุกรรมการพิจารณา"
         OptType_806(3).Caption = "หลังคณะอนุกรรมการพิจารณา"
         
'         txtYear_806.TabIndex = 0: txtSeq_806.TabIndex = 1
'         MskAddressOwner_806(0).TabIndex = 2: MskAddressOwner_806(1).TabIndex = 3
'         txtEq_Type806(0).TabIndex = 4: txtEq_Type806(1).TabIndex = 5
         
         mLock.UnlockUI
         txtYear_806.SetFocus
                  
         txtYear_806.Text = gUser.Default_Budget_Year
         MskAddressOwner_806(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtDescAddressOwner_806(0).Text = gUser.Org_Name
         
      Case "EMSR807"
         fraReport(3).Visible = True
         Call fraReport(3).ZOrder(0)
         'Label806.Caption = "บัญชีเครื่องจักรกลฯ ที่มีอายุใช้งานเกินอายุมาตรฐานที่กำหนดเกิน X เท่า"
         OptType_806(2).value = True
         Call OptType_806_Click(2)
         OptType_806(0).value = True:
         
         Frame5(4).Caption = "คณะอนุกรรมการพิจารณา"
         OptType_806(2).Caption = "ก่อนคณะอนุกรรมการพิจารณา"
         OptType_806(3).Caption = "หลังคณะอนุกรรมการพิจารณา"
         
'         txtYear_806.TabIndex = 0: txtSeq_806.TabIndex = 1
'         MskAddressOwner_806(0).TabIndex = 2: MskAddressOwner_806(1).TabIndex = 3
'         txtEq_Type806(0).TabIndex = 4: txtEq_Type806(1).TabIndex = 5
         
         mLock.UnlockUI
         txtYear_806.SetFocus
                  
         txtYear_806.Text = gUser.Default_Budget_Year
         MskAddressOwner_806(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtDescAddressOwner_806(0).Text = gUser.Org_Name
         
      Case "EMSR808"
         fraReport(3).Visible = True
         Call fraReport(3).ZOrder(0)
         'Label806.Caption = "บัญชีเครื่องจักรกลฯ ที่ระงับจำหน่าย"
         OptType_806(2).value = True
         Call OptType_806_Click(2)
         OptType_806(0).value = True:
         
         Frame5(4).Caption = "คณะอนุกรรมการพิจารณา"
         OptType_806(2).Caption = "ก่อนคณะอนุกรรมการพิจารณา"
         OptType_806(3).Caption = "หลังคณะอนุกรรมการพิจารณา"
         
'         txtYear_806.TabIndex = 0: txtSeq_806.TabIndex = 1
'         MskAddressOwner_806(0).TabIndex = 2: MskAddressOwner_806(1).TabIndex = 3
'         txtEq_Type806(0).TabIndex = 4: txtEq_Type806(1).TabIndex = 5
         
         mLock.UnlockUI
         txtYear_806.SetFocus
                  
         txtYear_806.Text = gUser.Default_Budget_Year
         MskAddressOwner_806(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtDescAddressOwner_806(0).Text = gUser.Org_Name
      '--
      
      Case "EMSR825"
         fraReport(3).Visible = True
         Call fraReport(3).ZOrder(0)
         'Label806.Caption = "บัญชีเครื่องจักรกลฯ ที่ระงับจำหน่าย"
         OptType_806(2).value = True
         Call OptType_806_Click(2)
         OptType_806(0).value = True:
         
         Frame5(4).Caption = "การเสนอ"
         OptType_806(2).Caption = "ก่อนพิจารณาเสนอ"
         OptType_806(3).Caption = "หลังพิจารณาเสนอ"
         
'         txtYear_806.TabIndex = 0: txtSeq_806.TabIndex = 1
'         MskAddressOwner_806(0).TabIndex = 2: MskAddressOwner_806(1).TabIndex = 3
'         txtEq_Type806(0).TabIndex = 4: txtEq_Type806(1).TabIndex = 5
         
         mLock.UnlockUI
         txtYear_806.SetFocus
                  
         txtYear_806.Text = gUser.Default_Budget_Year
         MskAddressOwner_806(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtDescAddressOwner_806(0).Text = gUser.Org_Name
      '--
      
     Case "EMSR812"
         fraReport(4).Visible = True
         Call fraReport(4).ZOrder(0)
         'Label812.Caption = "รายละเอียดเครื่องจักรกลฯ ขออนุมัติจำหน่ายจากคณะกรรมการบริหารฯ (ไม่เกิน X เท่า)"
         
'         mskDate_812.TabIndex = 0: txtYear_812.TabIndex = 1: txtSeq_812.TabIndex = 2
'         txtEq_Type812(0).TabIndex = 3: txtEq_Type812(1).TabIndex = 4
'         mskOrg_812(0).TabIndex = 5: mskOrg_812(1).TabIndex = 6
         
         mLock.UnlockUI
         mskDate_812.SetFocus
                  
         txtYear_812.Text = gUser.Default_Budget_Year
         mskOrg_812(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_812(0).Text = gUser.Org_Name
          
      Case "EMSR813"
         fraReport(4).Visible = True
         Call fraReport(4).ZOrder(0)
         'Label812.Caption = "รายละเอียดเครื่องจักรกลฯ ที่ได้รับอนุมัติแทงจำหน่ายจากอธิบดีกรมทางหลวง (เกิน X เท่า)"
         
'         mskDate_812.TabIndex = 0: txtYear_812.TabIndex = 1: txtSeq_812.TabIndex = 2
'         txtEq_Type812(0).TabIndex = 3: txtEq_Type812(1).TabIndex = 4
'         mskOrg_812(0).TabIndex = 5: mskOrg_812(1).TabIndex = 6
         
         mLock.UnlockUI
         mskDate_812.SetFocus
                  
         txtYear_812.Text = gUser.Default_Budget_Year
         mskOrg_812(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_812(0).Text = gUser.Org_Name
         
      Case "EMSR814"
         fraReport(4).Visible = True
         Call fraReport(4).ZOrder(0)
         'Label812.Caption = "รายละเอียดเครื่องจักรกลฯ ที่ระงับจำหน่าย"
         
'         mskDate_812.TabIndex = 0: txtYear_812.TabIndex = 1: txtSeq_812.TabIndex = 2
'         txtEq_Type812(0).TabIndex = 3: txtEq_Type812(1).TabIndex = 4
'         mskOrg_812(0).TabIndex = 5: mskOrg_812(1).TabIndex = 6
         
         mLock.UnlockUI
         mskDate_812.SetFocus
                  
         txtYear_812.Text = gUser.Default_Budget_Year
         mskOrg_812(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_812(0).Text = gUser.Org_Name
         
      Case "EMSR815"
         fraReport(5).Visible = True
         Call fraReport(5).ZOrder(0)
         
         'Label815.Caption = "สรุปผลการแทงจำหน่ายเครื่องจักรกลฯ"
'         txtYear_815.TabIndex = 0
         
         mLock.UnlockUI
         txtYear_815.SetFocus
         Label81.Visible = True
                  
         txtYear_815.Text = gUser.Default_Budget_Year
         mskOrg_812(3).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_812(3).Text = gUser.Org_Name
         
      Case "EMSR816"
         fraReport(8).Visible = True
  
         txtYear_816.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrg_816(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrgDesc_816(0).Text = gUser.Org_Name ' ORG_NAME
         
         Call fraReport(8).ZOrder(0)
         lbl817.Visible = False: mskDate_817.Visible = False: cmdCalen_817.Visible = False
         'Label816.Caption = "บัญชีเครื่องจักรกลที่ควรจำหน่าย / ควรระงับ นอกเงินทุนหมุนเวียน"
         cboDisType.listindex = 0
         
'         txtYear_816.TabIndex = 0: txtSeq_816.TabIndex = 1: mskOrg_816(0).TabIndex = 2: mskOrg_816(1).TabIndex = 3
'         txtEq_816(0).TabIndex = 4: txtEq_816(1).TabIndex = 5: cboDisType.TabIndex = 6
                  
         mLock.UnlockUI
         txtYear_816.SetFocus
         
      Case "EMSR817"
         fraReport(8).Visible = True
         
         txtYear_816.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrg_816(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrgDesc_816(0).Text = gUser.Org_Name ' ORG_NAME
         
         Call fraReport(8).ZOrder(0)
         lbl817.Visible = True: mskDate_817.Visible = True: cmdCalen_817.Visible = True
         'Label816.Caption = "รายละเอียดเครื่องจักรกลที่ อนุมัติ / ระงับ จำหน่าย"
         cboDisType.listindex = 0
         
'         mskDate_817.TabIndex = 0
'         txtYear_816.TabIndex = 1: txtSeq_816.TabIndex = 2: mskOrg_816(0).TabIndex = 3: mskOrg_816(1).TabIndex = 4
'         txtEq_816(0).TabIndex = 5: txtEq_816(1).TabIndex = 6: cboDisType.TabIndex = 7
                  
         mLock.UnlockUI
         mskDate_817.SetFocus
      
      Case "EMSR818", "EMSRD01"
         fraReport(6).Visible = True
         
         If mTreeSelectedKey = "EMSRD01" Then
             cboProductType(0).Visible = True
             lblProductType(0).Visible = True
         Else
             cboProductType(0).Visible = False
             lblProductType(0).Visible = False
         End If
         
         txtYear_818.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         MskAddressOwner_818(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtDescAddressOwner_818(0).Text = gUser.Org_Name ' ORG_NAME
         
         Call fraReport(6).ZOrder(0)
         'Label818.Caption = "ความคืบหน้าในการแทงจำหน่ายพัสดุอื่นๆ "

'         txtYear_818.TabIndex = 0: MskAddressOwner_818(0).TabIndex = 1: MskAddressOwner_818(1).TabIndex = 2
                  
         mLock.UnlockUI
         txtYear_818.SetFocus
         
      Case "EMSR819"
         fraReport(7).Visible = True
         
         txtyear_819.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrg_819(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrgDesc_819(0).Text = gUser.Org_Name ' ORG_NAME
         
         Call fraReport(7).ZOrder(0)
         fraOption.Visible = True
         optFlag(2).value = True
         'Label819.Caption = "รายงานสรุปผลการจำหน่ายเครื่องจักรกลและวิธีการจำหน่าย" & vbCrLf & "เครื่องจักรกลในเงินทุน"
         
'         txtyear_819.TabIndex = 0: txtSeq_819.TabIndex = 1: mskOrg_819(0).TabIndex = 2: mskOrg_819(1).TabIndex = 3
'         txtEq_819(0).TabIndex = 4: txtEq_819(1).TabIndex = 5
                  
         mLock.UnlockUI
         txtyear_819.SetFocus
         
         txtyear_819.Text = gUser.Default_Budget_Year
         mskOrg_819(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_819(0).Text = gUser.Org_Name
         
      Case "EMSR820"
         fraReport(7).Visible = True
         
         txtyear_819.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrg_819(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrgDesc_819(0).Text = gUser.Org_Name ' ORG_NAME
         
         Call fraReport(7).ZOrder(0)
         Frame5(0).Visible = False
         fraOption.Visible = True
         optFlag(2).value = True
         'Label819.Caption = "รายงานสรุปผลการจำหน่ายเครื่องจักรกลและวิธีการจำหน่าย" & vbCrLf & "เครื่องจักรกลนอกเงินทุน"
         
'         txtyear_819.TabIndex = 0: txtSeq_819.TabIndex = 1: mskOrg_819(0).TabIndex = 2: mskOrg_819(1).TabIndex = 3
'         txtEq_819(0).TabIndex = 4: txtEq_819(1).TabIndex = 5
                  
         mLock.UnlockUI
         txtyear_819.SetFocus
      
      Case "EMSR821"
         fraReport(9).Visible = True
         Call fraReport(9).ZOrder(0)
         'Label821.Caption = "รายงานผลการขายทอดตลาดเครื่องจักรกล ในเงินทุนหมุนเวียน"
         
'         mskDate_821(0).TabIndex = 0: mskDate_821(1).TabIndex = 1
'         mskOrg_821(0).TabIndex = 2: mskOrg_821(1).TabIndex = 3
'         txtEq_821(0).TabIndex = 4: txtEq_821(1).TabIndex = 5
                  
         mLock.UnlockUI
         mskDate_821(0).SetFocus
         
         mskOrg_821(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_821(0).Text = gUser.Org_Name
         
      Case "EMSR822"
         fraReport(9).Visible = True
         
         mskOrg_821(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrgDesc_821(0).Text = gUser.Org_Name ' ORG_NAME
         
         Call fraReport(9).ZOrder(0)
         'Label821.Caption = "รายงานผลการขายทอดตลาดเครื่องจักรกล นอกเงินทุนหมุนเวียน"
         
'         mskDate_821(0).TabIndex = 0: mskDate_821(1).TabIndex = 1
'         mskOrg_821(0).TabIndex = 2: mskOrg_821(1).TabIndex = 3
'         txtEq_821(0).TabIndex = 4: txtEq_821(1).TabIndex = 5
                  
         mLock.UnlockUI
         mskDate_821(0).SetFocus
      
      Case "EMSR827", "EMSR828", "EMSR829"
         fraReport(14).Visible = True
         Call fraReport(14).ZOrder(0)
         mLock.UnlockUI
         txtBudgetYear.SetFocus
         
         If mTreeSelectedKey = "EMSR825" Then
            Label87.ForeColor = &HFF0000
         Else
            Label87.ForeColor = &H0&
         End If
         
         txtBudgetYear.Text = gUser.Default_Budget_Year
         mskOrg_819(4).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_819(4).Text = gUser.Org_Name
         
      Case "EMSR826"
         fraReport(13).Visible = True
         Call fraReport(13).ZOrder(0)
         mLock.UnlockUI
         txtBudgetYear826.SetFocus
         
         txtBudgetYear826.Text = gUser.Default_Budget_Year
         mskOrg_819(3).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_819(3).Text = gUser.Org_Name
         
      Case "EMSR830"
         fraReport(15).Visible = True
         mLock.UnlockUI
         txtBudgetYear830.SetFocus
         
         txtBudgetYear830.Text = gUser.Default_Budget_Year
         
      Case "EMSF801"
         fraReport(10).Visible = True
         Call fraReport(10).ZOrder(0)

'         MskOrgJN1.TabIndex = 0: txtJN1.TabIndex = 1
                  
         mLock.UnlockUI
         MskOrgJN1.SetFocus
         
         MskOrgJN1.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtDescAddressOwnerJN1.Text = gUser.Org_Name
         
      Case "EMSF802"
         fraReport(11).Visible = True
         Call fraReport(11).ZOrder(0)
         
'         MskOrgJN2.TabIndex = 0: txtJN2.TabIndex = 1: MskMachineF802.TabIndex = 2
                  
         mLock.UnlockUI
         MskOrgJN2.SetFocus
         
         MskOrgJN2.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtDescAddressOwnerJN2.Text = gUser.Org_Name
         
      Case "EMSR823", "EMSR824", "EMSRD02"
         fraReport(12).Visible = True
         Call fraReport(12).ZOrder(0)
         
'         txtYear_823.TabIndex = 0
'         mskDate_823(0).TabIndex = 1
'         mskDate_823(1).TabIndex = 2
'
'         mskOrg_823(0).TabIndex = 3
'         mskOrg_823(1).TabIndex = 4
'         txtEq_Type823(0).TabIndex = 5
'         txtEq_Type823(1).TabIndex = 6
                  
         If mTreeSelectedKey = "EMSR824" Or mTreeSelectedKey = "EMSRD02" Then
            txtEq_Type823(0).Visible = False
            txtEq_Type823(1).Visible = False
            lblEq_Type823(0).Visible = False
            lblEq_Type823(1).Visible = False
            cmdEq_Type823(0).Visible = False
            cmdEq_Type823(1).Visible = False
            txtDescEq_Type823(0).Visible = False
            txtDescEq_Type823(1).Visible = False
         Else
            txtEq_Type823(0).Visible = True
            txtEq_Type823(1).Visible = True
            lblEq_Type823(0).Visible = True
            lblEq_Type823(1).Visible = True
            cmdEq_Type823(0).Visible = True
            cmdEq_Type823(1).Visible = True
            txtDescEq_Type823(0).Visible = True
            txtDescEq_Type823(1).Visible = True
         End If
         
         If mTreeSelectedKey = "EMSRD02" Then
             cboProductType(1).Visible = True
             cboProductType(1).Top = 2070
             lblProductType(1).Visible = True
             lblProductType(1).Top = 2130
         Else
             cboProductType(1).Visible = False
             cboProductType(1).Top = 2790
             lblProductType(1).Visible = False
             lblProductType(1).Top = 2850
         End If
         
         mLock.UnlockUI
         txtYear_823.SetFocus
         
         txtYear_823.Text = gUser.Default_Budget_Year
         mskOrg_823(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc_823(0).Text = gUser.Org_Name
   
      Case Else
            mLock.UnlockUI
            chkToFile.value = CHK_FALSE
            mLock.lockUI
            chkToFile.enabled = False
            txtToFile.Text = ""
            For i = 0 To COUNT_REP - 1
               fraReport(i).Top = CONST_FRA_CONDITION_TOP
               fraReport(i).Visible = False
               fraReport(i).Caption = "เงื่อนไขการออกรายงาน"
            Next
            fraCondition.Visible = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreeReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreeReportClick", gErrhandler.LastErrMsg
End Sub

Private Sub txtEq_816_Change(Index As Integer)
On Error GoTo ErrHandle
txtEqDesc_816(Index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_816_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_816_GotFocus(Index As Integer)
On Error GoTo ErrHandle
Call SetHighLightTextBox(txtEq_816(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_816_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_816_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsgCaption As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

If Index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf Index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtEq_816(Index).Text) <> "" Then
      If Not Check_Type_machine(txtEq_816(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtEq_816(Index), txtEqDesc_816(Index), sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_816_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_819_Click(Index As Integer)
On Error GoTo ErrHandle

txtEqDesc_819(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_819_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtEq_819_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_819(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_819_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_819_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim sMsgCaption As String

If Index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรจาก"
ElseIf Index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรถึง"
End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtEq_819(Index).Text) <> "" Then
      If Not Check_Type_machine(txtEq_819(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtEq_819(Index), txtEqDesc_819(Index), sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_819_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtEq_821_Change(Index As Integer)
On Error GoTo ErrHandle

txtEqDesc_821(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_821_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_821_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_821(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_821_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_821_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim sMsgCaption As String

If Index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf Index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtEq_821(Index).Text) <> "" Then
      If Not Check_Type_machine(txtEq_821(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtEq_821(Index), txtEqDesc_821(Index), sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_821_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtEq_Type_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescEq_Type(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_Type(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim sMsgCaption As String

If Index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf Index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtEq_Type(Index).Text) <> "" Then
      If Not Check_Type_machine(txtEq_Type(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtEq_Type(Index), txtDescEq_Type(Index), sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type806_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescEq_Type806(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type806_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type806_GotFocus(Index As Integer)
On Error GoTo ErrHandle
Call SetHighLightTextBox(txtEq_Type806(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type806_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type806_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsgCaption As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

If Index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf Index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtEq_Type806(Index).Text) <> "" Then
      If Not Check_Type_machine(txtEq_Type806(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtEq_Type806(Index), txtDescEq_Type806(Index), sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type806_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type812_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescEq_Type812(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type812_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type812_GotFocus(Index As Integer)
On Error GoTo ErrHandle
Call SetHighLightTextBox(txtEq_Type812(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type812_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type812_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsgCaption As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

If Index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf Index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtEq_Type812(Index).Text) <> "" Then
      If Not Check_Type_machine(txtEq_Type812(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtEq_Type812(Index), txtDescEq_Type812(Index), sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type812_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type823_Change(Index As Integer)
On Error GoTo ErrHandle

   txtDescEq_Type823(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type823_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type823_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEq_Type823(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type823_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type823_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   Dim sMsgCaption As String
      If Not mLock.lockUI Then
         Exit Sub
      End If
   
   If Index = 0 Then
     sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
   ElseIf Index = 1 Then
     sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
   End If
   
   If KeyCode = vbKeyReturn Then
      If Trim$(txtEq_Type823(Index).Text) <> "" Then
         If Not Check_Type_machine(txtEq_Type823(Index), sMsgCaption) Then GoTo BEFORE_EXIT
         If Not GetEQ_Type_Code(txtEq_Type823(Index), txtDescEq_Type823(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type812_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSeq_806_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtSeq_806)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSeq_806_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSeq_812_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtSeq_812)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSeq_812_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSeq_816_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtSeq_816)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSeq_816_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSequnce_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtSequnce)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSequnce_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_803_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_803)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_803_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_806_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_806)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_806_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_812_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_812)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_812_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_815_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_815)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_815_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_816_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_816)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_816_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_818_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_818)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_818_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtyear_819_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtyear_819)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtyear_819_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_823_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_823)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_823_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(mskDate)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

