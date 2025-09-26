VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS206 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7455
   ClientLeft      =   1320
   ClientTop       =   1995
   ClientWidth     =   12030
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7455
   ScaleWidth      =   12030
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   23
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9000
      TabIndex        =   25
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   22
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   21
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   20
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   26
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   28
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   345
         Left            =   120
         TabIndex        =   71
         Top             =   6375
         Width           =   11385
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   72
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   3420
            TabIndex        =   73
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   6300
            TabIndex        =   74
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   9360
            TabIndex        =   75
            Top             =   0
            Width           =   2025
            _ExtentX        =   3572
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   180
            TabIndex        =   79
            Top             =   45
            Width           =   555
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2760
            TabIndex        =   78
            Top             =   45
            Width           =   855
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8400
            TabIndex        =   77
            Top             =   45
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5580
            TabIndex        =   76
            Top             =   45
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdDep_Rent 
         Caption         =   "..."
         Height          =   300
         Left            =   1920
         Style           =   1  'Graphical
         TabIndex        =   63
         TabStop         =   0   'False
         Top             =   540
         Width           =   315
      End
      Begin VB.CommandButton cmdNum_id 
         Caption         =   "..."
         Height          =   300
         Left            =   3225
         Style           =   1  'Graphical
         TabIndex        =   62
         Top             =   180
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5580
         Style           =   1  'Graphical
         TabIndex        =   59
         Top             =   180
         Width           =   315
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   3540
         Left            =   180
         TabIndex        =   30
         Top             =   2790
         Width           =   11355
         Begin VB.ComboBox cboType_Rent 
            Height          =   315
            Left            =   2430
            TabIndex        =   7
            Top             =   1680
            Width           =   1935
         End
         Begin VB.OptionButton optMeter 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ไม่รวม"
            Height          =   195
            Index           =   1
            Left            =   9555
            TabIndex        =   65
            Top             =   2085
            Width           =   855
         End
         Begin VB.OptionButton optMeter 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวม"
            Height          =   195
            Index           =   0
            Left            =   8820
            TabIndex        =   64
            Top             =   2085
            Value           =   -1  'True
            Width           =   585
         End
         Begin VB.CommandButton cmdWorkOrgID 
            Caption         =   "..."
            Height          =   300
            Left            =   3120
            Style           =   1  'Graphical
            TabIndex        =   53
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   9450
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   600
            Width           =   315
         End
         Begin VB.CommandButton cmdPrEqIndType 
            Caption         =   "..."
            Height          =   300
            Left            =   3105
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   1320
            Width           =   315
         End
         Begin VB.CommandButton cmdPrEqType 
            Caption         =   "..."
            Height          =   300
            Left            =   3105
            Style           =   1  'Graphical
            TabIndex        =   37
            Top             =   960
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   9450
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmd3 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   9960
            TabIndex        =   19
            Top             =   960
            Width           =   1335
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Left            =   3105
            Style           =   1  'Graphical
            TabIndex        =   31
            Top             =   600
            Width           =   315
         End
         Begin VB.CommandButton cmd2 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   9960
            TabIndex        =   18
            Top             =   600
            Width           =   1335
         End
         Begin VB.CommandButton cmd1 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   9960
            TabIndex        =   17
            Top             =   240
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Left            =   2415
            TabIndex        =   4
            Top             =   600
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   2
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            ForceKey        =   -1  'True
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
         Begin EMS.SmartTextBox txtCaurse 
            Height          =   315
            Left            =   2415
            TabIndex        =   11
            Top             =   2760
            Width           =   8730
            _ExtentX        =   15399
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            ForceKey        =   -1  'True
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtPrEqTypeCode 
            Height          =   315
            Left            =   2415
            TabIndex        =   5
            Top             =   960
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            ForceKey        =   -1  'True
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Left            =   3495
            TabIndex        =   39
            Top             =   600
            Width           =   3420
            _ExtentX        =   6033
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtPrEqTypeName 
            Height          =   315
            Left            =   3495
            TabIndex        =   40
            Top             =   960
            Width           =   3420
            _ExtentX        =   6033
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtPrEqIndTypeName 
            Height          =   315
            Left            =   3495
            TabIndex        =   43
            Top             =   1320
            Width           =   3420
            _ExtentX        =   6033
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtTimeRent 
            Height          =   315
            Left            =   8340
            TabIndex        =   15
            Top             =   960
            Width           =   1110
            _ExtentX        =   1958
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   99999
            MaxLength       =   5
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtRateRent 
            Height          =   315
            Left            =   8340
            TabIndex        =   16
            Top             =   1320
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
            MaxLength       =   12
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtTotal 
            Height          =   315
            Left            =   8340
            TabIndex        =   49
            Top             =   1680
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   3
            MaxValue        =   9999999999999.99
            MaxLength       =   20
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtAccountCode 
            Height          =   315
            Left            =   4845
            TabIndex        =   10
            Top             =   2400
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtWorkOrgName 
            Height          =   315
            Left            =   3495
            TabIndex        =   54
            Top             =   240
            Width           =   3420
            _ExtentX        =   6033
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtCompanyName 
            Height          =   315
            Left            =   2415
            TabIndex        =   8
            Top             =   2040
            Width           =   4485
            _ExtentX        =   7911
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtLicenceNum 
            Height          =   315
            Left            =   2415
            TabIndex        =   9
            Top             =   2400
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            ForceKey        =   -1  'True
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   2415
            TabIndex        =   12
            Top             =   3120
            Width           =   8730
            _ExtentX        =   15399
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   8340
            TabIndex        =   13
            Top             =   240
            Width           =   1095
            _ExtentX        =   1931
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
            Left            =   8340
            TabIndex        =   14
            Top             =   600
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox txtWorkOrgID 
            Height          =   300
            Left            =   2400
            TabIndex        =   3
            Top             =   240
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPrEqIndTypeCode 
            Height          =   315
            Left            =   2415
            TabIndex        =   6
            Top             =   1320
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   1
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            ForceKey        =   -1  'True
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
         Begin VB.Label lblTimeUnit 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   9495
            TabIndex        =   80
            Top             =   990
            Width           =   465
         End
         Begin VB.Label Label26 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   9510
            TabIndex        =   67
            Top             =   1725
            Width           =   345
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   9510
            TabIndex        =   66
            Top             =   1365
            Width           =   345
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1695
            TabIndex        =   58
            Top             =   3120
            Width           =   675
         End
         Begin VB.Label lblDriver 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมพนักงานขับหรือไม่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7110
            TabIndex        =   57
            Top             =   2070
            Width           =   1575
         End
         Begin VB.Label lblLicenceNum 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขทะเบียน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1140
            TabIndex        =   56
            Top             =   2400
            Width           =   1230
         End
         Begin VB.Label lblCompanyName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เช่าจากบริษัท"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1425
            TabIndex        =   55
            Top             =   2040
            Width           =   945
         End
         Begin VB.Label lblWorkOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งเครื่องจักรกลปฏิบัติงาน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   165
            TabIndex        =   52
            Top             =   240
            Width           =   2205
         End
         Begin VB.Label lblAccountCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4125
            TabIndex        =   51
            Top             =   2430
            Width           =   630
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินค่าเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7095
            TabIndex        =   50
            Top             =   1710
            Width           =   1200
         End
         Begin VB.Label lblRateRent 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อัตราค่าเช่าจริง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7245
            TabIndex        =   48
            Top             =   1350
            Width           =   1050
         End
         Begin VB.Label lblTimeRent 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ระยะเวลาที่เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7260
            TabIndex        =   47
            Top             =   990
            Width           =   1035
         End
         Begin VB.Label lblEndDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่สิ้นสุดการเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7050
            TabIndex        =   46
            Top             =   630
            Width           =   1245
         End
         Begin VB.Label lblPrRentTypeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทค่าเช่าเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   465
            TabIndex        =   44
            Top             =   1680
            Width           =   1905
         End
         Begin VB.Label lblPrEqIndCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มสภาพเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   765
            TabIndex        =   41
            Top             =   1320
            Width           =   1605
         End
         Begin VB.Label lblPrEqTypeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มประเภทเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   600
            TabIndex        =   38
            Top             =   960
            Width           =   1770
         End
         Begin VB.Label lblCaurse 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เหตุผลหรือความจำเป็นที่ขอเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   35
            Top             =   2760
            Width           =   2145
         End
         Begin VB.Label lblStartDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เริ่มเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7455
            TabIndex        =   33
            Top             =   240
            Width           =   840
         End
         Begin VB.Label lblEqTypeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1170
            TabIndex        =   32
            Top             =   600
            Width           =   1200
         End
      End
      Begin EMS.SmartTextBox txtLocationName 
         Height          =   315
         Left            =   2280
         TabIndex        =   27
         Top             =   540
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
         Left            =   1185
         TabIndex        =   0
         Top             =   180
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
         Left            =   4440
         TabIndex        =   1
         Top             =   180
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtCommitOrgName 
         Height          =   315
         Left            =   7980
         TabIndex        =   68
         Top             =   540
         Width           =   3510
         _ExtentX        =   6191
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtCommitOrg 
         Height          =   315
         Left            =   7260
         TabIndex        =   69
         Top             =   540
         Width           =   675
         _ExtentX        =   1191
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox txtLocationID 
         Height          =   300
         Left            =   1200
         TabIndex        =   2
         Top             =   540
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1875
         Left            =   180
         TabIndex        =   36
         Top             =   915
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   3307
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   1
         Column(1)       =   "frmEMSS206.frx":0000
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS206.frx":00C8
         FormatStyle(2)  =   "frmEMSS206.frx":0224
         FormatStyle(3)  =   "frmEMSS206.frx":02D4
         FormatStyle(4)  =   "frmEMSS206.frx":0388
         FormatStyle(5)  =   "frmEMSS206.frx":0460
         FormatStyle(6)  =   "frmEMSS206.frx":0518
         FormatStyle(7)  =   "frmEMSS206.frx":05F8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS206.frx":0618
      End
      Begin VB.Label lblCommitOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานผู้อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5880
         TabIndex        =   70
         Top             =   540
         Width           =   1320
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3780
         TabIndex        =   61
         Top             =   225
         Width           =   570
      End
      Begin VB.Label lblDocNo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   225
         TabIndex        =   60
         Top             =   225
         Width           =   915
      End
      Begin VB.Label lblLocation 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   60
         TabIndex        =   29
         Top             =   540
         Width           =   1080
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7620
      TabIndex        =   24
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS206"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private mOldEqTypeCode As String
Private mOldPrEqTypeCode As String
Private mOldPrEqIndTypeCode As String
Private mPasssearch As Boolean
Private mServiceName As String
Private mLock As clsLockUI
Private mAgrd As CgrdArray
Private mGrdData As CGridEX
Private mSCREEN_NO As String
Private Const MODULE_NAME = "frmEMSS206"
Private Const SCREEN_ID = "EMSS206"
Private Const TITLE_NAME = "การขอเช่าเครื่องจักรกลเอกชน"


Private Const C_COLUMN = 13
Private Const C_DOC_NO = 0
Private Const C_PR_RENT_ID = 1
Private Const C_DOC_DATE = 2
Private Const C_RENT_ORG_ID = 3
Private Const C_RENT_ORG_CODE = 4
Private Const C_RENT_ORG_NAME = 5
Private Const C_APPR_ORG_ID = 6
Private Const C_APPR_ORG_CODE = 7
Private Const C_APPR_ORG_NAME = 8
Private Const C_CREATE_USER = 9
Private Const C_CREATE_DATETIME = 10
Private Const C_UPDATE_USER = 11
Private Const C_UPDATE_DATETIME = 12

Private mData(0 To C_COLUMN - 1) As String
Private Const CS_WORK_ORG_ID = 0
Private Const CS_WORK_ORG_CODE = 1
Private Const CS_WORK_ORG_NAME = 2
Private Const CS_EQ_TYPE_CODE = 3
Private Const CS_EQ_TYPE_NAME = 4
Private Const CS_PR_EQ_TYPE_CODE = 5
Private Const CS_PR_EQ_TYPE_NAME = 6
Private Const CS_PR_EQ_IND_CODE = 7
Private Const CS_PR_EQ_IND_NAME = 8
Private Const CS_PR_RENT_TYPE_CODE = 9
Private Const CS_PR_RENT_TYPE_NAME = 10
Private Const CS_COMPANY_NAME = 11
Private Const CS_LICENSE_NUM = 12
Private Const CS_ACCOUNT_CODE = 13
Private Const CS_CAUSE = 14
Private Const CS_REMARK = 15
Private Const CS_BEGIN_DATE = 16
Private Const CS_END_DATE = 17
Private Const CS_TIME_RENT = 18
Private Const CS_RATE_RENT = 19
Private Const CS_FLAG_INC_DRIVER = 20

Private Const C1_COLUMN = 21
Private Const C1_EQ_TYPE_CODE = 0
Private Const C1_PR_EQ_TYPE_NAME = 1
Private Const C1_PR_EQ_IND_NAME = 2
Private Const C1_PR_RENT_TYPE_NAME = 3
Private Const C1_BEGIN_DATE = 4
Private Const C1_END_DATE = 5
Private Const C1_TIME_RENT = 6
Private Const C1_CAUSE = 7
Private Const C1_WORK_ORG_ID = 8
Private Const C1_WORK_ORG_CODE = 9
Private Const C1_WORK_ORG_NAME = 10
Private Const C1_PR_EQ_TYPE_CODE = 11
Private Const C1_PR_EQ_IND_CODE = 12
Private Const C1_PR_RENT_TYPE_CODE = 13
Private Const C1_COMPANY_NAME = 14
Private Const C1_LICENSE_NUM = 15
Private Const C1_ACCOUNT_CODE = 16
Private Const C1_REMARK = 17
Private Const C1_RATE_RENT = 18
Private Const C1_FLAG_INC_DRIVER = 19
Private Const C1_EQ_TYPE_NAME = 20
Private mset As Boolean

Private Sub cboType_Rent_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'Parinya 30/09/2004
   lblTimeUnit.Caption = GetRentUnitName(Left$(cboType_Rent.List(cboType_Rent.listindex), 1))
   
'   Select Case Left$(cboType_Rent.List(cboType_Rent.ListIndex), 1)
'      Case "A"
'         txtTimeRent.Text = 1
'         txtTimeRent.MaxValue = 1
'      Case "M"
'         txtTimeRent.Text = ""
'         txtTimeRent.MaxValue = 12
'      Case "D"
'         txtTimeRent.Text = ""
'         txtTimeRent.MaxValue = 0
'      Case "H"
'         txtTimeRent.Text = ""
'         txtTimeRent.MaxValue = 0
'   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Rent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Rent_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   lblTimeUnit.Caption = GetRentUnitName(Left$(cboType_Rent.List(cboType_Rent.listindex), 1))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Rent_LoctFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SetSubAdd
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddDataToGrid()
On Error GoTo ErrHandle
   Dim pData(0 To C1_COLUMN - 1) As String
   pData(C1_EQ_TYPE_NAME) = txtEqTypeName.Text
   pData(C1_PR_EQ_TYPE_NAME) = txtPrEqTypeName.Text
   pData(C1_PR_EQ_IND_NAME) = txtPrEqIndTypeName.Text
   pData(C1_PR_RENT_TYPE_NAME) = RentTypeCode2Name(Left$(cboType_Rent.List(cboType_Rent.listindex), 1))
   pData(C1_BEGIN_DATE) = Left$(DateDMY2YMD(mskDate(1).Text), 10)
   pData(C1_END_DATE) = Left$(DateDMY2YMD(mskDate(2).Text), 10)
   pData(C1_TIME_RENT) = txtTimeRent.Text
   pData(C1_CAUSE) = txtCaurse.Text
   pData(C1_WORK_ORG_ID) = txtWorkOrgID.tag
   pData(C1_WORK_ORG_CODE) = Left$(txtWorkOrgID.Text, 3) & Right$(txtWorkOrgID.Text, 2)
   pData(C1_WORK_ORG_NAME) = txtWorkOrgName.Text
   pData(C1_EQ_TYPE_CODE) = txtEqTypeCode.Text
   pData(C1_PR_EQ_TYPE_CODE) = txtPrEqTypeCode.Text
   pData(C1_PR_EQ_IND_CODE) = txtPrEqIndTypeCode.Text
   pData(C1_PR_RENT_TYPE_CODE) = Left$(cboType_Rent.List(cboType_Rent.listindex), 1)
   pData(C1_COMPANY_NAME) = txtCompanyName.Text
   pData(C1_LICENSE_NUM) = txtLicenceNum.Text
   pData(C1_ACCOUNT_CODE) = txtAccountCode.Text
   pData(C1_REMARK) = txtRemark.Text
   pData(C1_RATE_RENT) = txtRateRent.Text
   pData(C1_FLAG_INC_DRIVER) = IIf(optMeter(0).value, "Y", "N")
   Call mAgrd.Add(pData())
   mGrdData.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDataToGrid")
   Err.Raise gErrhandler.LastErrNo, "AddDataToGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetDataGridToScreen(pRow As Long)
On Error GoTo ErrHandle
   If pRow > 0 Then
      txtEqTypeCode.Text = mAgrd.data(pRow, C1_EQ_TYPE_CODE)
      txtEqTypeName.Text = mAgrd.data(pRow, C1_EQ_TYPE_NAME)
      txtPrEqTypeCode.Text = mAgrd.data(pRow, C1_PR_EQ_TYPE_CODE)
      txtPrEqTypeName.Text = mAgrd.data(pRow, C1_PR_EQ_TYPE_NAME)
      txtPrEqIndTypeCode.Text = mAgrd.data(pRow, C1_PR_EQ_IND_CODE)
      txtPrEqIndTypeName.Text = mAgrd.data(pRow, C1_PR_EQ_IND_NAME)
      Call MoveDataRentType(mAgrd.data(pRow, C1_PR_RENT_TYPE_CODE))
      mskDate(1).Text = BCDate(UserDate(mAgrd.data(pRow, C1_BEGIN_DATE), True))
      mskDate(2).Text = BCDate(UserDate(mAgrd.data(pRow, C1_END_DATE), True))
      txtTimeRent.Text = mAgrd.data(pRow, C1_TIME_RENT)
      txtCaurse.Text = mAgrd.data(pRow, C1_CAUSE)
      txtWorkOrgID.tag = mAgrd.data(pRow, C1_WORK_ORG_ID)
      txtWorkOrgID.Text = Left$(mAgrd.data(pRow, C1_WORK_ORG_CODE), 3) & "-" & Right$(mAgrd.data(pRow, C1_WORK_ORG_CODE), 2)
      txtWorkOrgName.Text = mAgrd.data(pRow, C1_WORK_ORG_NAME)
      txtCompanyName.Text = mAgrd.data(pRow, C1_COMPANY_NAME)
      txtLicenceNum.Text = mAgrd.data(pRow, C1_LICENSE_NUM)
      txtAccountCode.Text = mAgrd.data(pRow, C1_ACCOUNT_CODE)
      txtRemark.Text = mAgrd.data(pRow, C1_REMARK)
      txtRateRent.Text = mAgrd.data(pRow, C1_RATE_RENT)
      If mAgrd.data(pRow, C1_FLAG_INC_DRIVER) = "Y" Then
         optMeter(0).value = True
      Else
         optMeter(1).value = True
      End If
   Else
      Call ClearSubField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDataToGrid")
   Err.Raise gErrhandler.LastErrNo, "AddDataToGrid", gErrhandler.LastErrMsg
End Sub

Private Function RentTypeCode2Name(pCode As String) As String
On Error GoTo ErrHandle
   
   Select Case pCode
      Case gRentType.Annaul_Rate
         RentTypeCode2Name = gRentType.Annaul_Rate_name
      Case gRentType.Monthly_Rate
         RentTypeCode2Name = gRentType.Monthly_Rate_name
      Case gRentType.Daily_Rate
         RentTypeCode2Name = gRentType.Daily_Rate_name
      Case gRentType.Hourly_Rate
         RentTypeCode2Name = gRentType.Hourly_Rate_name
      Case gRentType.Fund_Support_Vehicle
         RentTypeCode2Name = gRentType.Fund_Support_Vehicle_name
   End Select
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RentTypeCode2Name")
   Err.Raise gErrhandler.LastErrNo, "RentTypeCode2Name", gErrhandler.LastErrMsg
End Function

Private Sub EditDataToGrid()
On Error GoTo ErrHandle
   mAgrd.data(grdData.row, C1_EQ_TYPE_NAME) = txtEqTypeName.Text
   mAgrd.data(grdData.row, C1_PR_EQ_TYPE_NAME) = txtPrEqTypeName.Text
   mAgrd.data(grdData.row, C1_PR_EQ_IND_NAME) = txtPrEqIndTypeName.Text
   mAgrd.data(grdData.row, C1_PR_RENT_TYPE_NAME) = RentTypeCode2Name(Left$(cboType_Rent.List(cboType_Rent.listindex), 1))
   mAgrd.data(grdData.row, C1_BEGIN_DATE) = Left$(DateDMY2YMD(mskDate(1).Text), 10)
   mAgrd.data(grdData.row, C1_END_DATE) = Left$(DateDMY2YMD(mskDate(2).Text), 10)
   mAgrd.data(grdData.row, C1_TIME_RENT) = txtTimeRent.Text
   mAgrd.data(grdData.row, C1_CAUSE) = txtCaurse.Text
   mAgrd.data(grdData.row, C1_WORK_ORG_ID) = txtWorkOrgID.tag
   mAgrd.data(grdData.row, C1_WORK_ORG_CODE) = Left$(txtWorkOrgID.Text, 3) & Right$(txtWorkOrgID.Text, 2)
   mAgrd.data(grdData.row, C1_WORK_ORG_NAME) = txtWorkOrgName.Text
   mAgrd.data(grdData.row, C1_EQ_TYPE_CODE) = txtEqTypeCode.Text
   mAgrd.data(grdData.row, C1_PR_EQ_TYPE_CODE) = txtPrEqTypeCode.Text
   mAgrd.data(grdData.row, C1_PR_EQ_IND_CODE) = txtPrEqIndTypeCode.Text
   mAgrd.data(grdData.row, C1_PR_RENT_TYPE_CODE) = Left$(cboType_Rent.List(cboType_Rent.listindex), 1)
   mAgrd.data(grdData.row, C1_COMPANY_NAME) = txtCompanyName.Text
   mAgrd.data(grdData.row, C1_LICENSE_NUM) = txtLicenceNum.Text
   mAgrd.data(grdData.row, C1_ACCOUNT_CODE) = txtAccountCode.Text
   mAgrd.data(grdData.row, C1_REMARK) = txtRemark.Text
   mAgrd.data(grdData.row, C1_RATE_RENT) = txtRateRent.Text
   mAgrd.data(grdData.row, C1_FLAG_INC_DRIVER) = IIf(optMeter(0).value, "Y", "N")
   Call mGrdData.RefreshRowIndex(grdData.row)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditDataToGrid")
   Err.Raise gErrhandler.LastErrNo, "EditDataToGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmd2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'   If Not ValidateSubField Then
'      GoTo BEFORE_EXIT
'   End If
'   If mSubMode <> initial Then
'      If mSubMode = Add Then
'         Call AddDataToGrid
'         Call ClearSubField
'         grdData.Row = mAgrd.ItemCount
'         Call SetSubAdd
'      ElseIf mSubMode = Edit Then
'         Call EditDataToGrid
'         Call SetSubInit(True)
'      End If
'   Else
'      Call EditDataToGrid
'   End If
   
   '////////////////////////
   
   If mSubMode = Initial Then
      If Not ValidateSubField Then
         GoTo BEFORE_EXIT
      End If
      Call EditDataToGrid
   Else
      If Not ValidateSubField Then
         GoTo BEFORE_EXIT
      End If
      If mSubMode = Add Then
         Call AddDataToGrid
         Call ClearSubField
         grdData.row = mAgrd.ItemCount
         Call SetSubAdd
      ElseIf mSubMode = edit Then
         Call EditDataToGrid
         Call SetSubInit(True)
      End If
   End If
   
   
   
   
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mSubMode = Initial Then
      If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
         Dim i As Long
         i = grdData.row
         Call mAgrd.Remove(grdData.row)
         mGrdData.Rebind
         
         If i > mAgrd.ItemCount Then
            i = mAgrd.ItemCount
         End If
         mLock.UnlockUI
         Call mGrdData.PromptForEdit(i)
         Call SetSubInit(True)
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      Call Refresh_GrdData
      Call SetSubInit(True)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd3_Click")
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
   Call MySetButton(Add)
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
   Dim pErrCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mMode = Add Then
      mPasssearch = False
      txtDocNo.Text = ""
      Call ClearField
      Call ClearSubField
      mAgrd.Clear
      mGrdData.Rebind
   Else
      Call ClearField
      Call ClearSubField
      mAgrd.Clear
      mGrdData.Rebind
      Call E2_LstPrivateRent(pErrCode)
   End If
   Call MySetButton(Initial)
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   Dim pErrCode As Long
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not mLock.LockUI Then
         Exit Sub
      End If
      If Not E2_DelPrivateRent(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      Call ClearField
      Call ClearSubField
      txtDocNo.Text = ""
      mAgrd.Clear
      mGrdData.Rebind
      mPasssearch = False
      Call MySetButton(Initial)
   Else
      If Not mLock.LockUI Then
         Exit Sub
      End If

      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then
      mLock.UnlockUI
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDep_Rent_Click()
On Error GoTo ErrHandle

   Dim frm As frmEMSS229
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtLocationID.tag = frm.gORG_ID
      txtLocationID.Text = frm.gORG_CODE & "-" & frm.gORG_SUBCODE
      txtLocationName.Text = frm.gORG_NAME
   End If
   Unload frm
   Set frm = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDep_Rent_Click")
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

   Call MySetButton(edit)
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

Private Sub cmdEqType_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbDefault
   Set frm = New frmEMSS129
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtEqTypeCode.Text = frm.gId
      txtEqTypeName.Text = frm.gDesc
      txtPrEqTypeCode.Text = ""
      txtPrEqTypeName.Text = ""
      txtPrEqIndTypeCode.Text = ""
      txtPrEqIndTypeName.Text = ""
   End If
   Unload frm
   Set frm = Nothing
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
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

Private Sub cmdNum_id_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS240
   Dim pErrCode As Long
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm = New frmEMSS240
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtDocNo.Text = frm.gDOC_NO
      If Not E2_LstPrivateRent(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      Call MySetButton(Initial)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNum_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command4_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   frmEMSS129.Show 1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command5_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   frmEMSS230.Show 1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command6_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   frmEMSS231.Show 1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command6_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrEqIndType_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS231
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If (Trim$(txtEqTypeCode.Text) = "" Or Trim$(txtEqTypeName.Text) = "") Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeCode), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmEMSS231
   Screen.MousePointer = vbDefault
   Load frm
   If Len(txtPrEqTypeCode.Text) > 0 Then
      frm.PrEqTypeCode = txtPrEqTypeCode.Text
   End If
   frm.EqTypeCode = txtEqTypeCode.Text
   If Not frm.NotFound Then
      frm.Show vbModal
      If Not frm.Cancel Then
         txtPrEqTypeCode.Text = frm.PrEqTypeCode
         If txtPrEqTypeCode.Text <> "" Then
            Call E2_GetPrEqType
         End If
         txtPrEqIndTypeCode.Text = frm.Code
         txtPrEqIndTypeName.Text = frm.Desc

         mOldPrEqIndTypeCode = frm.Code
      End If
   End If
   Unload frm
   Set frm = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrEqIndType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrEqType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS230
   Screen.MousePointer = vbDefault
   Set frm = New frmEMSS230
   frm.EqTypeCode = txtEqTypeCode.Text
   Load frm
   If frm.DataNotFound Then
      Unload frm
      Set frm = Nothing
      GoTo BEFORE_EXIT
   End If
   frm.Show vbModal
   If Not frm.Cancel Then
      txtEqTypeCode.Text = frm.EqTypeCode
      If Not GetEquipType Then
         GoTo BEFORE_EXIT
      End If
      txtPrEqTypeCode.Text = frm.Code
      txtPrEqTypeName.Text = frm.Desc
      Unload frm
      Set frm = Nothing
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrEqType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_InsPrivateRent(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim sData As String
Dim sCode As String
Dim i As Long
   E2_InsPrivateRent = False
   sCode = Trim$(txtDocNo.Text)
   pSASD = gSASc.SASDAlloc
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", IIf(mMode = Add, "I", "U")) Then GoTo BEFORE_EXIT
   If mMode = edit Then
      If Not SASDAddVar(gSASc, pSASD, "PR_RENT_ID", mData(C_PR_RENT_ID)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ROWS", mAgrd.ItemCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "COLUMNS", C1_COLUMN) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", Left$(DateDMY2YMD(mskDate(0).Text), 10)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_ID", txtLocationID.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_CODE", Left$(txtLocationID.Text, 3)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_NAME", txtLocationName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_ORG_CODE", gUser.Org_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_ORG_NAME", gUser.Org_Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.Org_Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_TASK", gUser.Org_Task) Then GoTo BEFORE_EXIT
   
   For i = 1 To mAgrd.ItemCount
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_ORG_ID", mAgrd.data(i, C1_WORK_ORG_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_ORG_CODE", Left$(mAgrd.data(i, C1_WORK_ORG_CODE), 3), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "WORK_ORG_NAME", mAgrd.data(i, C1_WORK_ORG_NAME), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", mAgrd.data(i, C1_EQ_TYPE_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_NAME", mAgrd.data(i, C1_EQ_TYPE_NAME), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_EQ_TYPE_CODE", mAgrd.data(i, C1_PR_EQ_TYPE_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_EQ_TYPE_NAME", mAgrd.data(i, C1_PR_EQ_TYPE_NAME), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_EQ_IND_CODE", mAgrd.data(i, C1_PR_EQ_IND_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_EQ_IND_NAME", mAgrd.data(i, C1_PR_EQ_IND_NAME), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_RENT_TYPE_CODE", mAgrd.data(i, C1_PR_RENT_TYPE_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_RENT_TYPE_NAME", mAgrd.data(i, C1_PR_RENT_TYPE_NAME), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "COMPANY_NAME", mAgrd.data(i, C1_COMPANY_NAME), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "LICENSE_NUM", mAgrd.data(i, C1_LICENSE_NUM), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "ACCOUNT_CODE", mAgrd.data(i, C1_ACCOUNT_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "CAUSE", mAgrd.data(i, C1_CAUSE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "REMARK", mAgrd.data(i, C1_REMARK), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "BEGIN_DATE", mAgrd.data(i, C1_BEGIN_DATE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "END_DATE", mAgrd.data(i, C1_END_DATE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "TIME_RENT", mAgrd.data(i, C1_TIME_RENT), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_RENT", Replace(mAgrd.data(i, C1_RATE_RENT), ",", ""), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_INC_DRIVER", mAgrd.data(i, C1_FLAG_INC_DRIVER), i - 1) Then GoTo BEFORE_EXIT
   Next i
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   mServiceName = "E2_InsPrivateRent"
'   rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_InsPrivateRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   E2_InsPrivateRent = True
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_InsPrivateRent")
   Err.Raise gErrhandler.LastErrNo, "E2_InsPrivateRent", gErrhandler.LastErrMsg
End Function

Private Function E2_DelPrivateRent(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim sData As String
Dim i As Long
   E2_DelPrivateRent = False
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDAddVar(gSASc, pSASD, "PR_RENT_ID", mData(C_PR_RENT_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.Org_Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_TASK", gUser.Org_Task) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   mServiceName = "E2_DelPrivateRent"
'   rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_DelPrivateRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   E2_DelPrivateRent = True
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_DelPrivateRent")
   Err.Raise gErrhandler.LastErrNo, "E2_DelPrivateRent", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   If Not ValidateField Then
      GoTo BEFORE_EXIT
   End If
   If Not E2_InsPrivateRent(pErrCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not E2_LstPrivateRent(pErrCode) Then
      GoTo BEFORE_EXIT
   End If
   Call MySetButton(Initial)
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS240
   Dim pErrCode As Long
   Set frm = New frmEMSS240
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtDocNo.Text = frm.gDOC_NO
      If Not E2_LstPrivateRent(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      Call MySetButton(Initial)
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

Private Sub cmdWorkOrgID_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS138
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbDefault
   Set frm = New frmEMSS138
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtWorkOrgID.tag = frm.gORG_ID
      txtWorkOrgID.Text = frm.gORG_CODE & "-" & frm.gORG_SUBCODE
      txtWorkOrgName.Text = frm.gORG_NAME
   End If
   Unload frm
   Set frm = Nothing
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdWorkOrgID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateField() As Boolean
On Error GoTo ErrHandle
   ValidateField = False
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date_MaskEd(mskDate(0), lblDocDate.Caption) Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtLocationID.Text = "___-___" Or Len(Trim$(txtLocationName.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblLocation.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtLocationID.Enabled Then txtLocationID.SetFocus
      GoTo BEFORE_EXIT
   End If
   If mAgrd.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการที่ขอเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   ValidateField = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateField")
   Err.Raise gErrhandler.LastErrNo, "ValidateField", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubField() As Boolean
On Error GoTo ErrHandle
   ValidateSubField = False
   If txtWorkOrgID.Text = "___-___" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblWorkOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtWorkOrgID.Enabled Then txtWorkOrgID.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtWorkOrgName.Text) = 0 Then
      If Not Validate_Org(txtWorkOrgID, , lblLocation.Caption) Then mLock.UnlockUI: If txtWorkOrgID.Enabled Then txtWorkOrgID.SetFocus: GoTo BEFORE_EXIT
      Dim pID As String
      Dim pName As String
      If Not LoadDataOrg(txtWorkOrgID, lblLocation.Caption, pName, pID) Then mLock.UnlockUI: If txtWorkOrgID.Enabled Then txtWorkOrgID.SetFocus: GoTo BEFORE_EXIT
      txtWorkOrgID.tag = pID
      txtWorkOrgName.Text = pName
   End If
   If Not txtEqTypeCode.ValidateInput(lblEqTypeCode.Caption) Then
      mLock.UnlockUI
      txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtEqTypeName.Text) = 0 Then
      If Not GetEquipType Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not txtPrEqTypeCode.ValidateInput(lblPrEqTypeCode.Caption) Then
      mLock.UnlockUI
      txtPrEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtPrEqTypeName.Text) = 0 Then
      If Not E2_GetPrEqType Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not txtPrEqIndTypeCode.ValidateInput(lblPrEqIndCode.Caption) Then
      GoTo BEFORE_EXIT
   End If
   If Len(txtPrEqIndTypeName.Text) = 0 Then
      If Not E2_GetPrivateEqInd Then
         GoTo BEFORE_EXIT
      End If
   End If
   If cboType_Rent.listindex < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPrRentTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboType_Rent.Enabled Then cboType_Rent.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtCompanyName.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCompanyName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCompanyName.Enabled Then txtCompanyName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtLicenceNum.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblLicenceNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtLicenceNum.Enabled Then txtLicenceNum.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not txtAccountCode.ValidateInput(lblAccountCode.Caption) Then
      GoTo BEFORE_EXIT
   End If
   If Not txtCaurse.ValidateInput(lblCaurse.Caption) Then
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date_MaskEd(mskDate(1), lblStartDate.Caption) Then
      mLock.UnlockUI
      If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date_MaskEd(mskDate(2), lblEndDate.Caption) Then
      mLock.UnlockUI
      If mskDate(2).Enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not CheckDateFromTo(mskDate(1).Text, mskDate(2), "วันที่ต้องการเช่า", "ต้องการเช่าถึงวันที่") Then
      mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(Replace(txtTimeRent.Text, ",", "")) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTimeRent.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTimeRent.Enabled Then txtTimeRent.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtRateRent.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRateRent.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRateRent.Enabled Then txtRateRent.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Select Case Left$(cboType_Rent.List(cboType_Rent.listindex), 1)
      Case gRentType.Annaul_Rate
         If val(Replace(txtTimeRent.Text, ",", "")) > (DateDiff("yyyy", Str2Date(mskDate(1).Text), Str2Date(mskDate(2).Text)) + 1) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblTimeRent.Caption, " ข้อมูลระยะเวลา" & gRentType.Annaul_Rate_name & "ที่เช่า" & vbCrLf & " ต้องไม่เกินระยะเวลาที่กำหนดจาก วันที่เริ่มเช่า ถึงวันที่สิ้นสุดการเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If txtTimeRent.Enabled Then txtTimeRent.SetFocus
            GoTo BEFORE_EXIT
         End If
      Case gRentType.Monthly_Rate
         If val(Replace(txtTimeRent.Text, ",", "")) > (DateDiff("m", Str2Date(mskDate(1).Text), Str2Date(mskDate(2).Text)) + 1) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblTimeRent.Caption, " ข้อมูลระยะเวลา" & gRentType.Monthly_Rate_name & "ที่เช่า" & vbCrLf & " ต้องไม่เกินระยะเวลาที่กำหนดจาก วันที่เริ่มเช่า ถึงวันที่สิ้นสุดการเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If txtTimeRent.Enabled Then txtTimeRent.SetFocus
            GoTo BEFORE_EXIT
         End If
      Case gRentType.Daily_Rate
         If val(Replace(txtTimeRent.Text, ",", "")) > (DateDiff("d", Str2Date(mskDate(1).Text), Str2Date(mskDate(2).Text)) + 1) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblTimeRent.Caption, " ข้อมูลระยะเวลา" & gRentType.Daily_Rate_name & "ที่เช่า" & vbCrLf & " ต้องไม่เกินระยะเวลาที่กำหนดจาก วันที่เริ่มเช่า ถึงวันที่สิ้นสุดการเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If txtTimeRent.Enabled Then txtTimeRent.SetFocus
            GoTo BEFORE_EXIT
         End If
      Case gRentType.Hourly_Rate
         If val(Replace(txtTimeRent.Text, ",", "")) > ((DateDiff("d", Str2Date(mskDate(1).Text), Str2Date(mskDate(2).Text)) + 1) * C_MAX_HOURPERDAY) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblTimeRent.Caption, " ข้อมูลระยะเวลา" & gRentType.Hourly_Rate_name & "ที่เช่า" & vbCrLf & " ต้องไม่เกินระยะเวลาที่กำหนดจาก วันที่เริ่มเช่า ถึงวันที่สิ้นสุดการเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If txtTimeRent.Enabled Then txtTimeRent.SetFocus
            GoTo BEFORE_EXIT
         End If
      
'      Case gRentType.Annaul_Rate
'         If val(Replace(txtTimeRent.Text, ",", "")) > 1 Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, lblTimeRent.Caption, " ข้อมูลระยะเวลา" & gRentType.Annaul_Rate_name & "ที่เช่า" & vbCrLf & "ต้องไม่เกินระยะเวลาที่กำหนดจาก วันที่เริ่มเช่า ถึงวันที่สิ้นสุดการเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            txtTimeRent.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'      Case gRentType.Monthly_Rate
'         If val(Replace(txtTimeRent.Text, ",", "")) > 12 Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, lblTimeRent.Caption, " ข้อมูลระยะเวลาที่เช่าต้องไม่เกินระยะเวลา" & vbCrLf & "ที่กำหนดจากวันที่เริ่มเช่าถึงวันที่สิ้นสุดการเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            txtTimeRent.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'      Case gRentType.Daily_Rate
'         If val(Replace(txtTimeRent.Text, ",", "")) > (DateDiff("d", Str2Date(mskDate(1).Text), Str2Date(mskDate(2).Text)) + 1) Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, lblTimeRent.Caption, " ข้อมูลระยะเวลาที่เช่าต้องไม่เกินระยะเวลา" & vbCrLf & "ที่กำหนดจากวันที่เริ่มเช่าถึงวันที่สิ้นสุดการเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            txtTimeRent.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'      Case gRentType.Hourly_Rate
'         If val(Replace(txtTimeRent.Text, ",", "")) > C_HOURPERDAY * (DateDiff("d", Str2Date(mskDate(1).Text), Str2Date(mskDate(2).Text)) + 1) Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, lblTimeRent.Caption, " ข้อมูลระยะเวลาที่เช่าต้องไม่เกินระยะเวลา" & vbCrLf & "ที่กำหนดจากวันที่เริ่มเช่าถึงวันที่สิ้นสุดการเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            txtTimeRent.SetFocus
'            GoTo BEFORE_EXIT
'         End If
   End Select
   
   Dim i As Long
   
   i = mAgrd.FindItem(C1_LICENSE_NUM, txtLicenceNum.Text, 0)
   If i > 0 Then
      If mSubMode = Add Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, lblLicenceNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtLicenceNum.Enabled Then txtLicenceNum.SetFocus
         GoTo BEFORE_EXIT
      End If
      If grdData.RowIndex(grdData.row) <> i Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, lblLicenceNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtLicenceNum.Enabled Then txtLicenceNum.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
'   ElseIf mSubMode = Edit Then
'      i = mAgrd.FindItem(C1_LICENSE_NUM, txtLicenceNum.Text, i + 1)
'      If i > 0 Then
'         Call GetResMsg(0, GetMsg(Duplicate_Data, lblLicenceNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If txtLicenceNum.Enabled Then txtLicenceNum.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If


   ValidateSubField = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubField")
   Err.Raise gErrhandler.LastErrNo, "ValidateSubField", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not mset Then
      mset = True
      mLock.UnlockUI
      txtDocNo.Enabled = True: txtDocNo.SetFocus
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

Private Sub SetCombotype_Rent()
On Error GoTo ErrHandle
   
   With cboType_Rent
      .AddItem gRentType.Annaul_Rate & Space(3) & ": " & gRentType.Annaul_Rate_name
      .AddItem gRentType.Monthly_Rate & Space(3) & ": " & gRentType.Monthly_Rate_name
      .AddItem gRentType.Daily_Rate & Space(3) & ": " & gRentType.Daily_Rate_name
      .AddItem gRentType.Hourly_Rate & Space(3) & ": " & gRentType.Hourly_Rate_name
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCombotype_Rent")
   Err.Raise gErrhandler.LastErrNo, "SetCombotype_Rent", gErrhandler.LastErrMsg
End Sub

Private Function E2_LstPrivateRent(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim tmpStatus As String
Dim pData2() As String
Dim pData(0 To C1_COLUMN - 1) As String
Dim i As Long
Dim j As Long
Dim blnCondition As Boolean
Dim oldIndex As String
Dim pSum As Double
   E2_LstPrivateRent = False
   mAgrd.Clear
   For i = LBound(mData()) To UBound(mData)
      mData(i) = ""
   Next i
   
   sCode = Trim$(txtDocNo.Text)
   If sCode = "" Then
    GoTo BEFORE_EXIT
   End If
   blnCondition = False
   pSASD = gSASc.SASDAlloc
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   mServiceName = "E2_LstPrivateRent"
'   rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, "E2_LstPrivateRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mGrdData.Rebind
      Call ClearField
      Call ClearSubField
      E2_LstPrivateRent = True
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   mData(C_DOC_NO) = gSASc.SASDGetValue(rcode, "DOC_NO")
   mData(C_PR_RENT_ID) = gSASc.SASDGetValue(rcode, "PR_RENT_ID")
   mData(C_DOC_DATE) = gSASc.SASDGetValue(rcode, "DOC_DATE")
   mData(C_RENT_ORG_ID) = gSASc.SASDGetValue(rcode, "RENT_ORG_ID")
   mData(C_RENT_ORG_CODE) = gSASc.SASDGetValue(rcode, "RENT_ORG_CODE")
   mData(C_RENT_ORG_NAME) = gSASc.SASDGetValue(rcode, "RENT_ORG_NAME")
   mData(C_APPR_ORG_ID) = gSASc.SASDGetValue(rcode, "APPR_ORG_ID")
   mData(C_APPR_ORG_CODE) = gSASc.SASDGetValue(rcode, "APPR_ORG_CODE")
   mData(C_APPR_ORG_NAME) = gSASc.SASDGetValue(rcode, "APPR_ORG_NAME")
   mData(C_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER")
   mData(C_CREATE_DATETIME) = gSASc.SASDGetValue(rcode, "CREATE_DATETIME")
   mData(C_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   mData(C_UPDATE_DATETIME) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME")

   

   For i = 0 To RowCount - 1
      pData2 = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
      pData(C1_WORK_ORG_ID) = pData2(CS_WORK_ORG_ID)
      pData(C1_WORK_ORG_CODE) = pData2(CS_WORK_ORG_CODE)
      pData(C1_WORK_ORG_NAME) = pData2(CS_WORK_ORG_NAME)
      pData(C1_EQ_TYPE_CODE) = pData2(CS_EQ_TYPE_CODE)
      pData(C1_EQ_TYPE_NAME) = pData2(CS_EQ_TYPE_NAME)
      pData(C1_PR_EQ_TYPE_CODE) = pData2(CS_PR_EQ_TYPE_CODE)
      pData(C1_PR_EQ_TYPE_NAME) = pData2(CS_PR_EQ_TYPE_NAME)
      pData(C1_PR_EQ_IND_CODE) = pData2(CS_PR_EQ_IND_CODE)
      pData(C1_PR_EQ_IND_NAME) = pData2(CS_PR_EQ_IND_NAME)
      pData(C1_PR_RENT_TYPE_CODE) = pData2(CS_PR_RENT_TYPE_CODE)
      pData(C1_PR_RENT_TYPE_NAME) = pData2(CS_PR_RENT_TYPE_NAME)
      pData(C1_COMPANY_NAME) = pData2(CS_COMPANY_NAME)
      pData(C1_LICENSE_NUM) = pData2(CS_LICENSE_NUM)
      pData(C1_ACCOUNT_CODE) = pData2(CS_ACCOUNT_CODE)
      pData(C1_CAUSE) = pData2(CS_CAUSE)
      pData(C1_REMARK) = pData2(CS_REMARK)
      pData(C1_BEGIN_DATE) = pData2(CS_BEGIN_DATE)
      pData(C1_END_DATE) = pData2(CS_END_DATE)
      pData(C1_TIME_RENT) = pData2(CS_TIME_RENT)
      pData(C1_RATE_RENT) = pData2(CS_RATE_RENT)
      pData(C1_FLAG_INC_DRIVER) = pData2(CS_FLAG_INC_DRIVER)
      Call mAgrd.Add(pData())
   Next
   mGrdData.Rebind
   E2_LstPrivateRent = True
   If Len(mData(C_PR_RENT_ID)) > 0 Then
      mPasssearch = True
      mskDate(0).Text = BCDate(UserDate(mData(C_DOC_DATE), True))
      txtLocationID.tag = mData(C_RENT_ORG_ID)
      txtLocationID.Text = Left$(mData(C_RENT_ORG_CODE), 3) & "-" & Right$(mData(C_RENT_ORG_CODE), 2)
      txtLocationName.Text = mData(C_RENT_ORG_NAME)
      txtCommitOrg.Text = Format_Org(mData(C_APPR_ORG_CODE))
      txtCommitOrgName.Text = mData(C_APPR_ORG_NAME)
      txtCreateUser.Text = mData(C_CREATE_USER)
      txtCreateDate.Text = BCDate(UserDate(mData(C_CREATE_DATETIME), False))
      txtUpdateUser.Text = mData(C_UPDATE_USER)
      txtUpdateDate.Text = BCDate(UserDate(mData(C_UPDATE_DATETIME), False))
   Else
      mPasssearch = False
   End If
   Call Refresh_GrdData
   Call MySetButton(Initial)
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_LstPrivateRent")
   Err.Raise gErrhandler.LastErrNo, "E2_LstPrivateRentv", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
   mskDate(0).Text = "__/__/____"
   txtLocationID.Text = "___-__"
   txtLocationName.Text = ""
   txtCommitOrg.Text = ""
   txtCommitOrgName.Text = ""
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearSubField()
On Error GoTo ErrHandle
   txtWorkOrgID.Text = "___-__"
   txtWorkOrgName.Text = ""
   mskDate(1).Text = "__/__/____"
   txtEqTypeCode.Text = ""
   txtEqTypeName.Text = ""
   mskDate(2).Text = "__/__/____"
   txtPrEqTypeCode.Text = ""
   txtPrEqTypeName.Text = ""
   txtTimeRent.Text = ""
   txtPrEqIndTypeCode.Text = ""
   txtPrEqIndTypeName.Text = ""
   txtRateRent.Text = ""
   cboType_Rent.listindex = -1
   lblTimeUnit.Caption = ""
   txtTotal.Text = ""
   txtCompanyName.Text = ""
   optMeter(0).value = True
   optMeter(1).value = False
   txtLicenceNum.Text = ""
   txtAccountCode.Text = ""
   txtCaurse.Text = ""
   txtRemark.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubField")
   Err.Raise gErrhandler.LastErrNo, "ClearSubField", gErrhandler.LastErrMsg
End Sub

Private Sub Refresh_GrdData()
On Error GoTo ErrHandle
   If mAgrd.ItemCount > 0 And grdData.row > 0 Then
      txtWorkOrgID.Text = Left$(mAgrd.data(grdData.row, C1_WORK_ORG_CODE), 3) & "-" & Right$(mAgrd.data(grdData.row, C1_WORK_ORG_CODE), 2)
      txtWorkOrgName.Text = mAgrd.data(grdData.row, C1_WORK_ORG_NAME)
      mskDate(1).Text = BCDate(UserDate(mAgrd.data(grdData.row, C1_BEGIN_DATE), True))
      txtEqTypeCode.Text = mAgrd.data(grdData.row, C1_EQ_TYPE_CODE)
      txtEqTypeName.Text = mAgrd.data(grdData.row, C1_EQ_TYPE_NAME)
      mskDate(2).Text = BCDate(UserDate(mAgrd.data(grdData.row, C1_END_DATE), True))
      txtPrEqTypeCode.Text = mAgrd.data(grdData.row, C1_PR_EQ_TYPE_CODE)
      txtPrEqTypeName.Text = mAgrd.data(grdData.row, C1_PR_EQ_TYPE_NAME)
      txtTimeRent.Text = mAgrd.data(grdData.row, C1_TIME_RENT)
      txtPrEqIndTypeCode.Text = mAgrd.data(grdData.row, C1_PR_EQ_IND_CODE)
      txtPrEqIndTypeName.Text = mAgrd.data(grdData.row, C1_PR_EQ_IND_NAME)
      txtRateRent.Text = Format_Number(mAgrd.data(grdData.row, C1_RATE_RENT))
      Call MoveDataRentType(mAgrd.data(grdData.row, C1_PR_RENT_TYPE_CODE))
      txtTotal.Text = mAgrd.data(grdData.row, C1_TIME_RENT) * mAgrd.data(grdData.row, C1_RATE_RENT)
      txtCompanyName.Text = mAgrd.data(grdData.row, C1_COMPANY_NAME)
      optMeter(0).value = IIf(mAgrd.data(grdData.row, C1_FLAG_INC_DRIVER) = "Y", True, False)
      optMeter(1).value = Not optMeter(0).value
      txtLicenceNum.Text = mAgrd.data(grdData.row, C1_LICENSE_NUM)
      txtAccountCode.Text = mAgrd.data(grdData.row, C1_ACCOUNT_CODE)
      txtCaurse.Text = mAgrd.data(grdData.row, C1_CAUSE)
      txtRemark.Text = mAgrd.data(grdData.row, C1_REMARK)
      If Len(txtRateRent.Text) > 0 And Len(txtTimeRent.Text) > 0 Then
         txtTotal.Text = Format_Number(val(Replace(txtRateRent.Text, ",", "")) * val(txtTimeRent.Text))
      End If
   Else
      Call ClearSubField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh_GrdData")
   Err.Raise gErrhandler.LastErrNo, "Refresh_GrdData", gErrhandler.LastErrMsg
   Resume
End Sub

Private Sub SetSubInit(Optional editable As Boolean = False)
On Error GoTo ErrHandle
   mSubMode = Initial
   If mAgrd.ItemCount = 0 Then
      editable = False
   End If
   grdData.Enabled = editable
   txtWorkOrgID.Enabled = editable
   cmdWorkOrgID.Enabled = editable
   mskDate(1).Enabled = editable
   cmdDate(1).Enabled = editable
   txtEqTypeCode.Enabled = editable
   cmdEqType.Enabled = editable
   mskDate(2).Enabled = editable
   cmdDate(2).Enabled = editable
   txtPrEqTypeCode.Enabled = editable
   cmdPrEqType.Enabled = editable
   txtTimeRent.Enabled = editable
   txtPrEqIndTypeCode.Enabled = editable
   cmdPrEqIndType.Enabled = editable
   txtRateRent.Enabled = editable
   cboType_Rent.Enabled = editable
   txtCompanyName.Enabled = editable
   optMeter(0).Enabled = editable
   optMeter(1).Enabled = editable
   txtLicenceNum.Enabled = editable
   txtAccountCode.Enabled = editable
   txtCaurse.Enabled = editable
   txtRemark.Enabled = editable
   cmd2.Caption = "แก้ไขรายการ"
   cmd3.Caption = "ลบรายการ"
   If mMode = Initial Then
      cmd1.Enabled = False
      cmd2.Enabled = False
      cmd3.Enabled = False
   Else
      cmd1.Enabled = True
      If mAgrd.ItemCount > 0 Then
         cmd2.Enabled = editable
         cmd3.Enabled = editable
      Else
         cmd2.Enabled = False
         cmd3.Enabled = False
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubInit")
   Err.Raise gErrhandler.LastErrNo, "SetSubInit", gErrhandler.LastErrMsg
End Sub

Private Sub SetSubAdd()
On Error GoTo ErrHandle
   mSubMode = Add
   Call ClearSubField
   grdData.Enabled = False
   txtWorkOrgID.Enabled = True
   cmdWorkOrgID.Enabled = True
   mskDate(1).Enabled = True
   cmdDate(1).Enabled = True
   txtEqTypeCode.Enabled = True
   cmdEqType.Enabled = True
   mskDate(2).Enabled = True
   cmdDate(2).Enabled = True
   txtPrEqTypeCode.Enabled = True
   cmdPrEqType.Enabled = True
   txtTimeRent.Enabled = True
   txtPrEqIndTypeCode.Enabled = True
   cmdPrEqIndType.Enabled = True
   txtRateRent.Enabled = True
   cboType_Rent.Enabled = True
   txtCompanyName.Enabled = True
   optMeter(0).Enabled = True
   optMeter(1).Enabled = True
   txtLicenceNum.Enabled = True
   txtAccountCode.Enabled = True
   txtCaurse.Enabled = True
   txtRemark.Enabled = True
   cmd2.Caption = "บันทึกรายการ"
   cmd3.Caption = "ยกเลิกรายการ"
'   lblTimeUnit.Caption = ""
   
   cmd1.Enabled = False
   cmd2.Enabled = True
   cmd3.Enabled = True
   mLock.UnlockUI
   txtWorkOrgID.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubAdd")
   Err.Raise gErrhandler.LastErrNo, "SetSubAdd", gErrhandler.LastErrMsg
End Sub

Private Sub SetSubEdit()
On Error GoTo ErrHandle
   mSubMode = edit
   grdData.Enabled = False
   txtWorkOrgID.Enabled = True
   cmdWorkOrgID.Enabled = True
   mskDate(1).Enabled = True
   cmdDate(1).Enabled = True
   txtEqTypeCode.Enabled = True
   cmdEqType.Enabled = True
   mskDate(2).Enabled = True
   cmdDate(2).Enabled = True
   txtPrEqTypeCode.Enabled = True
   cmdPrEqType.Enabled = True
   txtPrEqTypeName.Enabled = True
   txtTimeRent.Enabled = True
   txtPrEqIndTypeCode.Enabled = True
   cmdPrEqIndType.Enabled = True
   txtRateRent.Enabled = True
   cboType_Rent.Enabled = True
   txtCompanyName.Enabled = True
   optMeter(0).Enabled = True
   optMeter(1).Enabled = True
   txtLicenceNum.Enabled = True
   txtAccountCode.Enabled = True
   txtCaurse.Enabled = True
   txtRemark.Enabled = True
   txtWorkOrgID.SetFocus
   cmd1.Enabled = False
   cmd2.Enabled = True
   cmd2.Caption = "บันทึกรายการ"
   cmd3.Enabled = True
   cmd3.Caption = "ยกเลิกรายการ"
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSubEdit")
   Err.Raise gErrhandler.LastErrNo, "SetSubEdit", gErrhandler.LastErrMsg
End Sub

Private Sub MoveDataRentType(pType As String)
On Error GoTo ErrHandle
   Dim i As Long
   For i = 0 To cboType_Rent.ListCount - 1
      If Left$(cboType_Rent.List(i), 1) = pType Then
         cboType_Rent.listindex = i
         'Parinya 30/09/2004
         lblTimeUnit.Caption = GetRentUnitName(Left$(cboType_Rent.List(cboType_Rent.listindex), 1))
      End If
   Next i
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoveDataRentType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
   Dim COL As JSColumn

   Call Grid_Init_Default(grdData, False, True, True)
   'call In
   grdData.Columns.Clear
   grdData.ColumnHeaderHeight = 500
   Set COL = grdData.Columns.Add("รหัสเครื่องจักรกล", jgexText, jgexEditNone)
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignCenter
   COL.Width = 1400

   Set COL = grdData.Columns.Add("กลุ่มประเภท", jgexText, jgexEditNone)
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignLeft
   COL.Width = 2000

   Set COL = grdData.Columns.Add("กลุ่มสภาพ", jgexText, jgexEditNone)
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignLeft
   COL.Width = 1500

   Set COL = grdData.Columns.Add("ประเภท" & vbCrLf & "ค่าเช่า", jgexText, jgexEditNone)
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignLeft
   COL.Width = 800

   Set COL = grdData.Columns.Add("วันที่" & vbCrLf & "เริ่มเช่า", jgexText, jgexEditNone)
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignCenter
   COL.Width = 950

   Set COL = grdData.Columns.Add("วันที่สิ้นสุด" & vbCrLf & "การเช่า", jgexText, jgexEditNone)
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignCenter
   COL.Width = 950

   Set COL = grdData.Columns.Add("ระยะเวลา" & vbCrLf & "ที่เช่า", jgexText, jgexEditNone)
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignRight
   COL.Width = 900

   Set COL = grdData.Columns.Add("เหตุผลความจำเป็นที่ขอเช่า", jgexText, jgexEditNone)
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignLeft
   COL.Width = 2500

   Call mAgrd.init(C1_COLUMN)
   Call mGrdData.InitObject(grdData, mAgrd, , False)
   mGrdData.ColumnFormat(C1_BEGIN_DATE + 1) = cfDate
   mGrdData.ColumnFormat(C1_END_DATE + 1) = cfDate
   mGrdData.ColumnFormat(C1_TIME_RENT + 1) = cfNumber
   
   mGrdData.Prompt_Clear
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mAgrd = New CgrdArray
   Set mGrdData = New CGridEX

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   
   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdNum_id.tag = "SEARCH"
   Call SetTagPermission(Me)
   Call initGrid
   Call InitForm_Style(Me, True, True)
   Call SetCombotype_Rent
   Call MySetButton(Initial)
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

Private Sub MySetButton(p_iActMode As Enum_ScrMode)
   mMode = p_iActMode
   With frmEMSS208
   
      cmdAdd.Top = 6740
      cmdEdit.Top = 6740
      cmdDelete.Top = 6740
      cmdSave.Top = 6740
      cmdCancel.Top = 6740
      cmdSearch.Top = 6740
      cmdSave.Top = 6740
      cmdExit.Top = 6740
      
      Select Case p_iActMode
      
         Case Initial
            mskDate(0).Enabled = False
            cmdDate(0).Enabled = False
            
            
            cmdAdd.Enabled = True
            cmdEdit.Enabled = True
            cmdDelete.Enabled = True
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            cmdSearch.Enabled = True
            
            cmdAdd.Visible = True
            
            cmdEdit.Visible = mPasssearch
            cmdDelete.Visible = mPasssearch
            cmdSearch.Visible = True
            cmdCancel.Visible = False
            cmdSave.Visible = False
            cmdExit.Enabled = True
            cmdExit.Visible = True
            cmdSave.Left = 8940
            cmdCancel.Left = 10320
            cmdExit.Left = 10320
            Call SetSubInit(False)
            Call SetMode(Me, IIf(mPasssearch, Ready, Initial))
'            txtDocNo.Enabled = cmdSearch.Enabled
'            cmdNum_id.Enabled = cmdSearch.Enabled
            txtLocationID.Enabled = False
            cmdDep_Rent.Enabled = False
            cmdNum_id.Enabled = True
            If Me.Visible Then
               mLock.UnlockUI
               If txtDocNo.Enabled Then txtDocNo.SetFocus
            End If
         Case Add
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            
            mAgrd.Clear
            mGrdData.Rebind
            Call ClearField
            Call Refresh_GrdData
            cmdAdd.Enabled = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAdd.Visible = True
            cmdEdit.Visible = False
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            
            cmdExit.Enabled = False
            cmdExit.Visible = False
            cmdCancel.Left = 10320
            cmdSave.Left = 8940
            txtDocNo.Text = ""
            Call ClearField
            cmdNum_id.Enabled = False
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            txtLocationID.Enabled = True
            cmdDep_Rent.Enabled = True
            txtCommitOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
            txtCommitOrgName.Text = gUser.Org_Name
            mLock.UnlockUI
            txtDocNo.SetFocus
            Call SetSubInit(True)
         Case edit
            cmdNum_id.Enabled = False
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            
            cmdAdd.Enabled = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAdd.Visible = False
            cmdEdit.Visible = True
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            cmdCancel.Left = 10320
            cmdSave.Left = 8940
            mLock.UnlockUI
            txtDocNo.SetFocus
            Call SetSubInit(True)
            

      End Select
   End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing 'New clsLockUI
   Set mAgrd = Nothing 'New CgrdArray
   Set mGrdData = Nothing 'New CGridEX
   Set frmEMSS206 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   txtWorkOrgID.tag = mAgrd.data(grdData.row, C1_WORK_ORG_ID)
   Call Refresh_GrdData
   'Call SetDataGridToScreen(grdData.Row)
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
   mskDate(Index).SelStart = 0
   mskDate(Index).SelLength = Len(mskDate(Index).Text)
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If mMode = Add Or mMode = edit Then GoTo BEFORE_EXIT
   mPasssearch = False
   mAgrd.Clear
   mGrdData.Rebind
   Call ClearField
   Call ClearSubField
   Call MySetButton(Initial)
   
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
   Dim pErrCode As Long
   If mMode = Initial And KeyAscii = vbKeyReturn Then
      If Len(txtDocNo.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDocNo.Enabled Then txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not E2_LstPrivateRent(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      If mAgrd.ItemCount = 0 Then
         Call ClearField
         Call ClearSubField
      End If
      Call MySetButton(Initial)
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

Private Function GetEquipType() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetEquipType = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtEqTypeCode.Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") <> "Y" Then
      Call MsgBox("รหัสเครื่องจักรดังกล่าวไม่ได้ใช้งานแล้ว", vbCritical, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   sOutput = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   txtEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   GetEquipType = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipType")
   Err.Raise gErrhandler.LastErrNo, "GetEquipType", gErrhandler.LastErrMsg
End Function

Private Sub txtEqTypeCode_Change()
On Error GoTo ErrHandle
   If mOldEqTypeCode <> txtEqTypeCode.Text Then
      mOldEqTypeCode = txtEqTypeCode.Text
      txtEqTypeName.Text = ""
      If mOldPrEqTypeCode <> txtPrEqTypeCode.Text Then
         mOldPrEqTypeCode = txtPrEqTypeCode.Text
         txtPrEqTypeCode.Text = ""
         txtPrEqTypeName.Text = ""
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii = vbKeyReturn Then
      If Len(txtEqTypeCode.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      Call GetEquipType
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtProdNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_GetPrEqType() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String
Dim i As Long
Dim pData() As String
   E2_GetPrEqType = False
   pSASD = gSASc.SASDAlloc
         
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtEqTypeCode.Text)
   'input Data

   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", txtEqTypeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_CODE", txtPrEqTypeCode.Text) Then GoTo BEFORE_EXIT
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_GetPrEqType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_GetPrEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") <> "Y" Then
      Call MsgBox("รหัสกลุ่มประเภทเครื่องจักรดังกล่าวไม่ได้ใช้งานแล้ว", vbCritical, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrEqTypeCode.Enabled Then txtPrEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   txtPrEqTypeName.Text = gSASc.SASDGetValue(rcode, "PR_EQ_TYPE_NAME")
   E2_GetPrEqType = True
   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetPrEqType")
   Err.Raise gErrhandler.LastErrNo, "E2_GetPrEqType", gErrhandler.LastErrMsg
End Function

Private Function E2_GetPrivateEqInd() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String
Dim i As Long
Dim pData() As String
    E2_GetPrivateEqInd = False
   pSASD = gSASc.SASDAlloc
         
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtEqTypeCode.Text)
   'input Data

   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", txtEqTypeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_CODE", txtPrEqTypeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PR_EQ_IND_CODE", txtPrEqIndTypeCode.Text) Then GoTo BEFORE_EXIT
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_GetPrivateEqInd", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_GetPrivateEqInd", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") <> "Y" Then
      Call MsgBox("รหัสกลุ่มสภาพเครื่องจักรกลดังกล่าวไม่ได้ใช้งานแล้ว", vbCritical, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrEqIndTypeCode.Enabled Then txtPrEqIndTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   txtPrEqIndTypeName.Text = gSASc.SASDGetValue(rcode, "PR_EQ_IND_NAME")
    E2_GetPrivateEqInd = True
   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "     E2_GetPrivateEqInd")
   Err.Raise gErrhandler.LastErrNo, "   E2_GetPrivateEqInd", gErrhandler.LastErrMsg
End Function

Private Sub txtLocationID_Change()
On Error GoTo ErrHandle
   txtLocationName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLocationID_Change")
   Err.Raise gErrhandler.LastErrNo, "txtLocationID_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtLocationID_GotFocus()
   txtLocationID.SelStart = 0
   txtLocationID.SelLength = Len(txtLocationID.Text)
End Sub

Private Sub txtLocationID_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If Not Validate_Org(txtLocationID, , lblLocation.Caption) Then mLock.UnlockUI: If txtLocationID.Enabled Then txtLocationID.SetFocus: GoTo BEFORE_EXIT
      Dim pID As String
      Dim pName As String
      If Not LoadDataOrg(txtLocationID, lblLocation.Caption, pName, pID) Then mLock.UnlockUI: If txtLocationID.Enabled Then txtLocationID.SetFocus: GoTo BEFORE_EXIT
      txtLocationID.tag = pID
      txtLocationName.Text = pName
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtLocationID_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRateRent_Change()
On Error GoTo ErrHandle
'   If Len(txtRateRent.Text) > 0 And Len(txtTimeRent.Text) > 0 Then
'      txtTotal.Text = Format_Number(val(Replace(txtRateRent.Text, ",", "")) * val(txtTimeRent.Text))
'   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRateRent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRateRent_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRateRent)
   txtTotal.Text = Format_Number(val(Replace(txtRateRent.Text, ",", "")) * val(txtTimeRent.Text))
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRateRent_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRateRent_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If txtRateRent.Text = "" Then GoTo BEFORE_EXIT
  
   If Len(txtRateRent.Text) > 0 And Len(txtTimeRent.Text) > 0 Then
      txtRateRent.Text = Format_Number(Trim$(txtRateRent.Text), 2, False)
      txtTotal.Text = Format_Number(val(Replace(txtRateRent.Text, ",", "")) * val(txtTimeRent.Text))
      txtTotal.Text = Format_Number(Trim$(txtTotal.Text), 2, True)
      txtRateRent.Text = Format_Number(Trim$(txtRateRent.Text), 2, True)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRateRent_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTimeRent_Change()
On Error GoTo ErrHandle
   
'   If Len(txtRateRent.Text) > 0 And Len(txtTimeRent.Text) > 0 Then
'      txtTotal.Text = val(Replace(txtRateRent.Text, ",", "")) * val(txtTimeRent.Text)
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTimeRent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTimeRent_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Len(txtRateRent.Text) > 0 And Len(txtTimeRent.Text) > 0 Then
      txtTotal.Text = val(Replace(txtRateRent.Text, ",", "")) * val(txtTimeRent.Text)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTimeRent_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtWorkOrgID_Change()
On Error GoTo ErrHandle
   txtWorkOrgName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtWorkOrgID_Change")
   Err.Raise gErrhandler.LastErrNo, "txtWorkOrgID_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtWorkOrgID_GotFocus()
   txtWorkOrgID.SelStart = 0
   txtWorkOrgID.SelLength = Len(txtWorkOrgID.Text)
End Sub

Private Sub txtWorkOrgID_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If Not Validate_Org(txtWorkOrgID, , lblLocation.Caption) Then mLock.UnlockUI: If txtWorkOrgID.Enabled Then txtWorkOrgID.SetFocus: GoTo BEFORE_EXIT
      Dim pID As String
      Dim pName As String
      If Not LoadDataOrg(txtWorkOrgID, lblLocation.Caption, pName, pID) Then mLock.UnlockUI: If txtWorkOrgID.Enabled Then txtWorkOrgID.SetFocus: GoTo BEFORE_EXIT
      txtWorkOrgID.tag = pID
      txtWorkOrgName.Text = pName
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtWorkOrgID_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrEqIndTypeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mOldPrEqIndTypeCode <> txtPrEqIndTypeCode.Text Then
      mOldPrEqIndTypeCode = txtPrEqIndTypeCode.Text
      txtPrEqIndTypeName.Text = ""
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrEqIndTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrEqIndTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If Len(txtEqTypeCode.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
         
      End If
      
      If Len(txtPrEqTypeCode.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPrEqTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPrEqTypeCode.Enabled Then txtPrEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Len(txtPrEqIndTypeCode.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPrEqIndCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPrEqIndTypeCode.Enabled Then txtPrEqIndTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      Call E2_GetPrivateEqInd
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrEqIndTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrEqTypeCode_Change()
On Error GoTo ErrHandle
   txtPrEqTypeName.Text = ""
   txtPrEqIndTypeCode.Text = ""
   txtPrEqIndTypeName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrEqTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii = vbKeyReturn Then
      If Len(txtEqTypeCode.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Len(txtPrEqTypeCode.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPrEqTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPrEqTypeCode.Enabled Then txtPrEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      Call E2_GetPrEqType
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrEqTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetRentUnitName(RentTypeCode As String) As String
On Error GoTo ErrHandle

   Select Case Trim$(RentTypeCode)
   Case ""
      GetRentUnitName = ""
   Case gRentType.Annaul_Rate
      GetRentUnitName = "ปี"
   Case gRentType.Monthly_Rate
      GetRentUnitName = "เดือน"
   Case gRentType.Daily_Rate
      GetRentUnitName = "วัน"
   Case gRentType.Hourly_Rate
      GetRentUnitName = "ชั่วโมง"
   Case Else
      GetRentUnitName = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRentUnitName")
   Err.Raise gErrhandler.LastErrNo, "GetDataintomskDoh_no", gErrhandler.LastErrMsg
End Function

