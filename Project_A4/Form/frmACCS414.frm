VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS414 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12960
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9300
   ScaleWidth      =   12960
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   4
      Top             =   -60
      Width           =   11715
      Begin VB.Frame Frame6 
         BackColor       =   &H00E8EFE0&
         Height          =   1350
         Left            =   90
         TabIndex        =   45
         Top             =   3975
         Width           =   11535
         Begin VB.CommandButton cmdBuilding 
            Caption         =   "..."
            Height          =   315
            Left            =   3750
            Style           =   1  'Graphical
            TabIndex        =   47
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   2
            Left            =   3750
            Style           =   1  'Graphical
            TabIndex        =   46
            Top             =   600
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRecieveDate 
            Height          =   315
            Left            =   1410
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   600
            Width           =   1005
            _ExtentX        =   1773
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
         Begin EMS.SmartTextBox txtUnitPrice 
            Height          =   315
            Left            =   1410
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   960
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            Alignment       =   1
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   2700
            TabIndex        =   50
            Top             =   600
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtUsefulLife 
            Height          =   315
            Left            =   5835
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   600
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtUsefulLife_N 
            Height          =   315
            Left            =   6705
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   600
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtUnitPrice_N 
            Height          =   315
            Left            =   3150
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   960
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtBuildCode 
            Height          =   315
            Left            =   1410
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   240
            Width           =   2300
            _ExtentX        =   4048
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
         Begin EMS.SmartTextBox txtBuildName 
            Height          =   315
            Left            =   5835
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   240
            Width           =   5600
            _ExtentX        =   9869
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
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ชื่อครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4995
            TabIndex        =   63
            Top             =   300
            Width           =   750
         End
         Begin VB.Label lblBuildNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเลขครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   62
            Top             =   300
            Width           =   1200
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2910
            TabIndex        =   61
            Top             =   1020
            Width           =   195
         End
         Begin VB.Label lblUsefulLife 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "อายุการใช้งาน(ปี)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4545
            TabIndex        =   60
            Top             =   660
            Width           =   1200
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6420
            TabIndex        =   59
            Top             =   660
            Width           =   195
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2460
            TabIndex        =   58
            Top             =   660
            Width           =   195
         End
         Begin VB.Label lblReceiveDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่ตรวจรับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   57
            Top             =   660
            Width           =   885
         End
         Begin VB.Label lblUnitPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ราคาต่อหน่วย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   405
            TabIndex        =   56
            Top             =   1020
            Width           =   960
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลหลังการปรับปรุง"
         Height          =   990
         Left            =   90
         TabIndex        =   30
         Top             =   5340
         Width           =   11535
         Begin EMS.SmartTextBox txtDeValueACCR_O 
            Height          =   315
            Left            =   2130
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   570
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtPostAccDiff 
            Height          =   315
            Left            =   3840
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   210
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtAssetNetValue_O 
            Height          =   315
            Left            =   7650
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   570
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtDeprecValue_O 
            Height          =   315
            Left            =   7650
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   210
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtAssetNetValue_N 
            Height          =   315
            Left            =   9360
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   570
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtDeprecValue_N 
            Height          =   315
            Left            =   9360
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   210
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtDeValueACCR_N 
            Height          =   315
            Left            =   3840
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   570
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            Alignment       =   1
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
         Begin VB.Label lblDepValue 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   9120
            TabIndex        =   44
            Top             =   270
            Width           =   195
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3600
            TabIndex        =   43
            Top             =   630
            Width           =   195
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9120
            TabIndex        =   42
            Top             =   630
            Width           =   195
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "มูลค่าสุทธิ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6945
            TabIndex        =   41
            Top             =   630
            Width           =   660
         End
         Begin VB.Label lblDepValue 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ค่าเสื่อมราคาสินทรัพย์รายเดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   5430
            TabIndex        =   40
            Top             =   270
            Width           =   2175
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ส่วนต่างค่าเสื่อมราคาสินทรัพย์ที่ลงบัญชีแล้ว"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   780
            TabIndex        =   39
            Top             =   270
            Width           =   2985
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ค่าเสื่อมสะสม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1125
            TabIndex        =   38
            Top             =   630
            Width           =   900
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสาร"
         Height          =   1755
         Left            =   90
         TabIndex        =   14
         Top             =   150
         Width           =   11535
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   8220
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   8220
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   585
            Width           =   375
         End
         Begin VB.CommandButton cmdSearchHeader 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   4020
            TabIndex        =   15
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRegBuild 
            Height          =   315
            Left            =   2340
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   585
            Width           =   1650
            _ExtentX        =   2910
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   7035
            TabIndex        =   19
            Top             =   585
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   7035
            TabIndex        =   20
            Top             =   210
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReason 
            Height          =   315
            Left            =   2340
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1335
            Width           =   7470
            _ExtentX        =   13176
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtDocType 
            Height          =   315
            Left            =   2340
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   960
            Width           =   7470
            _ExtentX        =   13176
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
         Begin EMS.SmartTextBox txtDocNO 
            Height          =   315
            Left            =   2340
            TabIndex        =   23
            Top             =   210
            Width           =   1650
            _ExtentX        =   2910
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
         Begin VB.Label lblStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ : "
            ForeColor       =   &H000000FF&
            Height          =   285
            Left            =   8730
            TabIndex        =   65
            Top             =   240
            Width           =   2775
         End
         Begin VB.Label lblReason 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สาเหตุที่ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1020
            TabIndex        =   29
            Top             =   1380
            Width           =   1245
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสารปรับปรุงสินทรัพย์"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   4665
            TabIndex        =   28
            Top             =   255
            Width           =   2310
         End
         Begin VB.Label lblRegDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสารลงทะเบียนคุม"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   4665
            TabIndex        =   27
            Top             =   630
            Width           =   2310
         End
         Begin VB.Label lblRegBuild 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงเอกสารลงทะเบียนคุม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   45
            TabIndex        =   26
            Top             =   630
            Width           =   2220
         End
         Begin VB.Label lblRegType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1050
            TabIndex        =   25
            Top             =   1005
            Width           =   1215
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารปรับปรุงสินทรัพย์"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   45
            TabIndex        =   24
            Top             =   255
            Width           =   2220
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   120
         TabIndex        =   5
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   3300
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   6240
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   9300
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   13
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   12
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   11
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   10
            Top             =   180
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2025
         Left            =   90
         TabIndex        =   64
         Top             =   1920
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   3572
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS414.frx":0000
         FormatStyle(2)  =   "frmACCS414.frx":015C
         FormatStyle(3)  =   "frmACCS414.frx":020C
         FormatStyle(4)  =   "frmACCS414.frx":02C0
         FormatStyle(5)  =   "frmACCS414.frx":0398
         FormatStyle(6)  =   "frmACCS414.frx":0450
         FormatStyle(7)  =   "frmACCS414.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS414.frx":0550
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยันปรับปรุง"
      Height          =   375
      Left            =   3930
      TabIndex        =   2
      Top             =   6735
      Width           =   1815
   End
   Begin VB.CommandButton cmdnotApprove 
      Caption         =   "ไม่อนุมัติให้ปรับปรุง"
      Height          =   375
      Left            =   5850
      TabIndex        =   0
      Top             =   6735
      Width           =   1815
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   1
      Top             =   6735
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS414"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS414"
Private Const SCREEN_ID = "ACCS414"
Private Const TITLE_NAME = "ยืนยันปรับปรุงสินทรัพย์ กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร"

Private Const CALEN_REG_DOC = 0
Private Const CALEN_DOC_NO = 1
Private Const CALEN_RECIEVE = 2

Private Enum col
   C_NO
   C_BUILD_NO
   C_BUILD_NAME
   C_RECEIVE_DATE_N
   C_USEFUL_LIFE_N
   C_QUANTITY
   C_UNIT_SHORT_NAME
   C_PRICE_N
   C_DEPREC_ACCR
   C_BUILD_EX_ID
   C_RECEIVE_DATE
   C_USEFUL_LIFE
   C_PRICE
   C_DEPREC_VALUE_O
   C_DEPREC_VALUE_N
   C_DEVALUE_ACCR_O
   C_DEVALUE_ACCR_N
   C_ASSET_NET_VALUE_O
   C_ASSET_NET_VALUE_N
   C_POST_ACC_DIFF
   C_COUNT
End Enum

Private pData() As String

Private mAdjBuildDocID As String

Private mRegDocID As String
Private mRegDocType As String

Private mDocStatus As String
Private mBuildID As String
Private mBuildNo As String
Private mBuildName As String
Private mUsefullife As String
Private mPrice As String
Private mUnitID As String
Private mReceiveDate As String
Private mUnitShortName As String
Private lngTmpRow As Long

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray



Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   mLock.UnlockUI
   If mskDate(Index).Visible And mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdnotApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
'===============================================================
   If MsgBox("ไม่อนุมัติให้ปรับปรุงสินทรัพย์ ใช่หรือไม่", _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
'===============================================================
   If Not NoApproveDoc Then GoTo BEFORE_EXIT
'===============================================================
   If Not LoadGetAdjAssetBuildExDoc Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet
'===============================================================
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdnotApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS411s
   If Not mLock.lockUI Then
      Exit Sub
   End If

'Set frm = New frmACCS414s
Set frm = New frmACCS411s
   frm.P_FROM_ACCS414 = True
   frm.show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtDocNO.Text = frm.P_DOC_NO
   If Not LoadGetAdjAssetBuildExDoc Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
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

Private Sub cmdSearchHeader_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS411s
   If Not mLock.lockUI Then
      Exit Sub
   End If

Set frm = New frmACCS411s
   frm.P_FROM_ACCS414 = True
   frm.show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtDocNO.Text = frm.P_DOC_NO
   If Not LoadGetAdjAssetBuildExDoc Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchHeader_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
'===============================================================
   If MsgBox(TITLE_NAME & "หรือไม่", _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
'===============================================================
   If Not ApproveDoc Then GoTo BEFORE_EXIT
'===============================================================
   If Not LoadGetAdjAssetBuildExDoc Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet
'===============================================================
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   ReDim pData(col.C_COUNT)
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdSearchHeader.tag = "SEARCH"
   cmdApprove.tag = "APPROVE"
   cmdnotApprove.tag = "REJECT"

   Call LoadInterface
   Call SetTabIndex
   lblDepValue(0).Visible = False
   lblDepValue(1).Visible = False
   txtDeprecValue_O.Visible = False
   txtDeprecValue_N.Visible = False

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

Private Sub LoadInterface()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadP2PicCalen(cmdCalen(CALEN_REG_DOC), cmdCalen(CALEN_DOC_NO), cmdCalen(CALEN_RECIEVE))
   iMode = Initial
   Call SetMode(Me, iMode)
   dMode = Initial
   Call SetLocalMode(dMode)
   txtRegBuild.Locked = True
   cmdCalen(CALEN_DOC_NO).Enabled = False
   cmdCalen(CALEN_RECIEVE).Enabled = False
   cmdCalen(CALEN_REG_DOC).Enabled = False
   mskDate(CALEN_DOC_NO).Enabled = False
   mskDate(CALEN_RECIEVE).Enabled = False
   mskDate(CALEN_REG_DOC).Enabled = False
   txtReason.Locked = True
   cmdApprove.Enabled = False
   cmdnotApprove.Enabled = False
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "LoadInterface")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 13, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 9, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน(ปี)", 13, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 11, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมราคารายเดือน", 15, jgexAlignRight, , , False)
   m_TotalWidth = 100
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(col.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS414 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
      mBuildID = mCArray(grdData.row, col.C_BUILD_EX_ID)
      mBuildNo = mCArray(grdData.row, col.C_BUILD_NO)
      mBuildName = mCArray(grdData.row, col.C_BUILD_NAME)
      mUsefullife = mCArray(grdData.row, col.C_USEFUL_LIFE_N)
      mPrice = mCArray(grdData.row, col.C_PRICE_N)
      mReceiveDate = mCArray(grdData.row, col.C_RECEIVE_DATE_N)
      mUnitShortName = mCArray(grdData.row, col.C_UNIT_SHORT_NAME)
      
      txtBuildCode.Text = mBuildNo
      txtBuildName.Text = mBuildName
      txtRecieveDate.Text = mCArray(grdData.row, col.C_RECEIVE_DATE)
      txtUsefulLife.Text = mCArray(grdData.row, col.C_USEFUL_LIFE)
      txtUnitPrice.Text = mCArray(grdData.row, col.C_PRICE)
      txtRecieveDate.Text = mCArray(grdData.row, col.C_RECEIVE_DATE)
      txtUnitPrice.Text = mCArray(grdData.row, col.C_PRICE)
      txtUsefulLife.Text = mCArray(grdData.row, col.C_USEFUL_LIFE)
      If mCArray(grdData.row, col.C_RECEIVE_DATE) <> mCArray(grdData.row, col.C_RECEIVE_DATE_N) Then
         If mReceiveDate = "" Then
            mskDate(CALEN_RECIEVE).Text = gConstMskDate
         Else
            mskDate(CALEN_RECIEVE).Text = mReceiveDate
         End If
      Else
         mskDate(CALEN_RECIEVE).Text = gConstMskDate
      End If
      If mCArray(grdData.row, col.C_PRICE) <> mCArray(grdData.row, col.C_PRICE_N) Then
         txtUnitPrice_N.Text = mPrice
      Else
         txtUnitPrice_N.Text = ""
      End If
      If mCArray(grdData.row, col.C_USEFUL_LIFE) <> mCArray(grdData.row, col.C_USEFUL_LIFE_N) Then
         txtUsefulLife_N.Text = mUsefullife
      Else
         txtUsefulLife_N.Text = ""
      End If
      
      txtAssetNetValue_O.Text = mCArray(grdData.row, col.C_ASSET_NET_VALUE_O)
      txtAssetNetValue_N.Text = mCArray(grdData.row, col.C_ASSET_NET_VALUE_N)
      txtDeprecValue_O.Text = mCArray(grdData.row, col.C_DEPREC_VALUE_O)
      txtDeprecValue_N.Text = mCArray(grdData.row, col.C_DEPREC_VALUE_N)
      txtDeValueACCR_O.Text = mCArray(grdData.row, col.C_DEVALUE_ACCR_O)
      txtDeValueACCR_N.Text = mCArray(grdData.row, col.C_DEVALUE_ACCR_N)
      txtPostAccDiff.Text = mCArray(grdData.row, col.C_POST_ACC_DIFF)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ApproveDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
ApproveDoc = False

   sServiceName = "A4_ConfAdjAssetDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", A4_SERVICE_OPTION_E) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_ASSET_DOC_ID", mAdjBuildDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", "C") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

ApproveDoc = True
BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveDoc")
   Err.Raise gErrhandler.LastErrNo, "ApproveDoc", gErrhandler.LastErrMsg
End Function

Private Function NoApproveDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
NoApproveDoc = False

   sServiceName = "A4_ConfAdjAssetDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", A4_SERVICE_OPTION_E) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_ASSET_DOC_ID", mAdjBuildDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

NoApproveDoc = True
BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "NoApproveDoc")
   Err.Raise gErrhandler.LastErrNo, "ApproveDoc", gErrhandler.LastErrMsg
End Function

Private Function LoadGetRegOffDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim i As Long
Dim rowCount As Long
LoadGetRegOffDoc = False

   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "A4_GetRegOffEqDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtRegBuild.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   txtRegBuild.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   mskDate(CALEN_REG_DOC).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   mRegDocType = SASDGetValue(gSaSc, rcode, "DOC_TYPE")
   If mRegDocType = A4_DOC_TYPE_01 Then
      txtDocType.Text = A4_DOC_TYPE_01_DESC
   ElseIf mRegDocType = A4_DOC_TYPE_02 Then
      txtDocType.Text = A4_DOC_TYPE_02_DESC
   ElseIf mRegDocType = A4_DOC_TYPE_03 Then
      txtDocType.Text = A4_DOC_TYPE_03_DESC
   End If
   mRegDocID = SASDGetValue(gSaSc, rcode, "REG_OFF_EQ_DOC_ID")

LoadGetRegOffDoc = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetRegOffDoc")
   Err.Raise gErrhandler.LastErrNo, "LoadGetRegOffDoc", gErrhandler.LastErrMsg
End Function




Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   Call ClearGrid
   Call ClearDetail
   Call ClearSubDetail
   mskDate(CALEN_DOC_NO).Text = gConstMskDate
   txtRegBuild.Text = ""
   mskDate(CALEN_REG_DOC).Text = gConstMskDate
   txtReason.Text = ""
   iMode = Initial
   cmdApprove.Enabled = False
   cmdnotApprove.Enabled = False
   lblStatus.Caption = "สถานะ : "
   Call SetMode(Me, iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNO.Text)) = 0 Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่เอกสารปรับปรุงสินทรัพย์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
   End If
   
   If Not LoadGetAdjAssetBuildExDoc Then
      txtDocNO.Text = ""
      GoTo BEFORE_EXIT
   End If
   Call SetButtonAfterGet
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRegBuild_Change()
On Error GoTo ErrHandle
   mskDate(CALEN_REG_DOC).Text = gConstMskDate
   mRegDocType = ""
   txtDocType.Text = ""
   mRegDocID = ""
   Call ClearGrid
   If iMode = Add Then
      dMode = Ready
      Call SetLocalMode(dMode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRegBuild_Change")
   Err.Raise gErrhandler.LastErrNo, "txtRegBuild_Change", gErrhandler.LastErrMsg
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle
   validateData = False

      If Len(txtDocNO.Text) <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation)
         GoTo BEFORE_EXIT
      End If

      If Not AccValidate_Date(mskDate(CALEN_DOC_NO).Text, lblDocDate.Caption, True, True) Then
         mLock.UnlockUI
         If mskDate(CALEN_DOC_NO).Enabled And mskDate(CALEN_DOC_NO).Visible Then mskDate(CALEN_DOC_NO).SetFocus
         GoTo BEFORE_EXIT
      End If

      If Len(txtRegBuild.Text) <= 0 And mRegDocID = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblRegBuild.Caption), , vbExclamation)
         mLock.UnlockUI
         If txtRegBuild.Enabled And txtRegBuild.Visible Then txtRegBuild.SetFocus
         GoTo BEFORE_EXIT
      ElseIf mRegDocID = "" Then
         If Not LoadGetRegOffDoc Then
            Call GetResMsg(0, GetMsg(No_Data_Found, lblRegBuild.Caption), , vbInformation)
            txtRegBuild.Text = ""
            mLock.UnlockUI
            If txtRegBuild.Enabled And txtRegBuild.Visible Then txtRegBuild.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If

      If Not AccValidate_Date_Compare(mskDate(CALEN_REG_DOC).Text, mskDate(CALEN_DOC_NO).Text, lblRegDate.Caption, lblDocDate.Caption, DATECMP_GREATER) Then
         mLock.UnlockUI
         If mskDate(CALEN_DOC_NO).Enabled And mskDate(CALEN_DOC_NO).Visible Then mskDate(CALEN_DOC_NO).SetFocus
         GoTo BEFORE_EXIT
      End If

      If grdData.rowCount <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "รายการครุภัณฑ์"), , vbExclamation)
         GoTo BEFORE_EXIT
      End If

   validateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
Dim i As Long
   ValidateDetail = False
   
   If txtBuildCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการครุภัณฑ์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To grdData.rowCount
      If dMode = Add Then
         If mBuildID = mCArray(i, col.C_BUILD_EX_ID) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblBuildNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Call ClearDetail
            GoTo BEFORE_EXIT
         End If
      Else
         If mBuildID = mCArray(i, col.C_BUILD_EX_ID) And grdData.row <> i Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblBuildNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   Next i
   
   If mskDate(CALEN_RECIEVE).Text = gConstMskDate And txtUsefulLife_N.Text = "" And UnFormat_Number(txtUnitPrice_N.Text) = UnFormat_Number("") Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดครุภัณฑ์ที่ต้องการแก้ไข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(CALEN_RECIEVE).Enabled And mskDate(CALEN_RECIEVE).Visible Then mskDate(CALEN_RECIEVE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CALEN_RECIEVE).Text <> gConstMskDate And mskDate(CALEN_RECIEVE).Text = txtRecieveDate.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblReceiveDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(CALEN_RECIEVE).Enabled And mskDate(CALEN_RECIEVE).Visible Then mskDate(CALEN_RECIEVE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtUsefulLife_N.Text <> "" And txtUsefulLife_N.Text = txtUsefulLife.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblUsefulLife.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtUsefulLife_N.Enabled And txtUsefulLife_N.Visible Then txtUsefulLife_N.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtUnitPrice_N.Text) <> UnFormat_Number("") And UnFormat_Number(txtUnitPrice_N.Text) = UnFormat_Number(txtUnitPrice.Text) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblUnitPrice.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtUnitPrice_N.Enabled And txtUnitPrice_N.Visible Then txtUnitPrice_N.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub txtRegBuild_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not LoadGetRegOffDoc Then
      Call GetResMsg(0, GetMsg(No_Data_Found, lblRegBuild.Caption), , vbInformation)
      txtRegBuild.Text = ""
      mLock.UnlockUI
      If txtRegBuild.Enabled And txtRegBuild.Visible Then txtRegBuild.SetFocus
      GoTo BEFORE_EXIT
   End If
   If iMode = Add Then
      dMode = Ready
      Call SetLocalMode(dMode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRegBuild_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLocalMode(dMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case dMode
   '================================================
      Case Initial
         cmdBuilding.Enabled = False
   '================================================
         grdData.Enabled = True
         txtUsefulLife_N.Locked = True
         txtUnitPrice_N.Locked = True
         mskDate(CALEN_RECIEVE).Enabled = False
         cmdCalen(CALEN_RECIEVE).Enabled = False
   '================================================
      Case Ready
   '================================================
         If grdData.rowCount > 0 Then
            If iMode = Edit Then cmdBuilding.Enabled = False
            If iMode = Add Then cmdBuilding.Enabled = True
            txtUsefulLife_N.Locked = False
            txtUnitPrice_N.Locked = False
            mskDate(CALEN_RECIEVE).Enabled = True
            cmdCalen(CALEN_RECIEVE).Enabled = True
         Else
            cmdBuilding.Enabled = False
            txtUsefulLife_N.Locked = True
            txtUnitPrice_N.Locked = True
            mskDate(CALEN_RECIEVE).Enabled = False
            cmdCalen(CALEN_RECIEVE).Enabled = False
         End If
   '================================================
         grdData.Enabled = True
   '================================================

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButtonAfterGet()
On Error GoTo ErrHandle
iMode = Ready
   Call SetMode(Me, iMode)
   cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
   cmdnotApprove.Enabled = cBoolTag(cmdApprove.tag)
   If mDocStatus <> A4_DOC_STATUS_S Then
      cmdApprove.Enabled = False
      cmdnotApprove.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonAfterGet")
   Err.Raise gErrhandler.LastErrNo, "SetButtonAfterGet", gErrhandler.LastErrMsg
End Sub
Private Sub ClearDetail()
On Error GoTo ErrHandle

      mBuildNo = ""
      mBuildName = ""
      mUsefullife = ""
      mPrice = ""
      mReceiveDate = ""
      mUnitShortName = ""

      txtBuildCode.Text = mBuildNo
      txtBuildName.Text = mBuildName
      txtRecieveDate.Text = mReceiveDate
      txtUsefulLife.Text = mUsefullife
      txtUnitPrice.Text = mPrice
      mskDate(CALEN_RECIEVE).Text = gConstMskDate
      txtUsefulLife_N.Text = mUsefullife
      txtUnitPrice_N.Text = mPrice

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearHeader()
On Error GoTo ErrHandle
   txtDocNO.Text = ""
   mskDate(CALEN_DOC_NO).Text = gConstMskDate
   txtRegBuild.Text = ""
   mskDate(CALEN_REG_DOC).Text = gConstMskDate
   txtReason.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearHeader")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearSubDetail()
On Error GoTo ErrHandle
   txtAssetNetValue_N.Text = ""
   txtAssetNetValue_O.Text = ""
   txtDeprecValue_N.Text = ""
   txtDeprecValue_O.Text = ""
   txtDeValueACCR_N.Text = ""
   txtDeValueACCR_O.Text = ""
   txtPostAccDiff.Text = ""
   txtCreateDate.Text = ""
   txtCreateUser.Text = ""
   txtUpdateDate.Text = ""
   txtUpdateUser.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearHeader")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   txtDocNO.tabIndex = Index
   Index = Index + 1
   cmdSearchHeader.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdApprove.tabIndex = Index
   Index = Index + 1
   cmdnotApprove.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   Index = Index + 1


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function LoadGetAdjAssetBuildExDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim rowCount As Long
Dim i As Long
Dim cls As clsPipeData
LoadGetAdjAssetBuildExDoc = False
   Set cls = New clsPipeData
   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A4_GetAdjAssetBuildExDoc"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtDocNO.Text)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mAdjBuildDocID = SASDGetValue(gSaSc, rcode, "ADJ_BUILD_EX_DOC_ID")
   txtDocNO.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   mskDate(CALEN_DOC_NO).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   txtRegBuild.Text = SASDGetValue(gSaSc, rcode, "REG_DOC_NO")
   mDocStatus = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   mRegDocID = SASDGetValue(gSaSc, rcode, "REG_DOC_ID")
   mskDate(CALEN_REG_DOC).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "REG_DOC_DATE"))
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   mRegDocType = SASDGetValue(gSaSc, rcode, "DOC_TYPE")
   If mRegDocType = A4_DOC_TYPE_01 Then
      txtDocType.Text = A4_DOC_TYPE_01_DESC
   ElseIf mRegDocType = A4_DOC_TYPE_02 Then
      txtDocType.Text = A4_DOC_TYPE_02_DESC
   ElseIf mRegDocType = A4_DOC_TYPE_03 Then
      txtDocType.Text = A4_DOC_TYPE_03_DESC
   End If
   
   Select Case mDocStatus
      Case "O"
         lblStatus.Caption = "สถานะ : จัดทำเอกสาร"
      Case "S"
         lblStatus.Caption = "สถานะ : ส่งข้อมูล (รอการยืนยัน)"
      Case "C"
         lblStatus.Caption = "สถานะ : ยืนยันปรับปรุงแล้ว"
      Case "N"
         lblStatus.Caption = "สถานะ : ไม่อนุมัติให้ปรับปรุง"
      Case Else:
         lblStatus.Caption = "สถานะ : "
   End Select
   
   txtReason.Text = SASDGetValue(gSaSc, rcode, "ADJ_REASON")
   rowCount = SASDGetValue(gSaSc, rcode, "RECORD_COUNT")
   ReDim pData(col.C_COUNT) As String
   With cls

      Call .init(gSaSc, ColumnPipe, rowCount, col.C_COUNT, rcode)
      Call .SetValue(col.C_BUILD_NO, "BUILD_NO")
      Call .SetValue(col.C_BUILD_NAME, "BUILD_EX_NAME")
      Call .SetValue(col.C_RECEIVE_DATE_N, "RECEIVE_DATE_N")
      Call .SetValue(col.C_USEFUL_LIFE_N, "USEFUL_LIFE_N")
      Call .SetValue(col.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(col.C_PRICE_N, "UNIT_PRICE_N")
      Call .SetValue(col.C_BUILD_EX_ID, "BUILD_EX_ID")
      Call .SetValue(col.C_RECEIVE_DATE, "RECEIVE_DATE_O")
      Call .SetValue(col.C_USEFUL_LIFE, "USEFUL_LIFE_O")
      Call .SetValue(col.C_PRICE, "UNIT_PRICE_O")
      Call .SetValue(col.C_DEPREC_VALUE_O, "DEPREC_VALUE_O")
      Call .SetValue(col.C_DEPREC_VALUE_N, "DEPREC_VALUE_N")
      Call .SetValue(col.C_DEVALUE_ACCR_O, "DEVALUE_ACCR_O")
      Call .SetValue(col.C_DEVALUE_ACCR_N, "DEVALUE_ACCR_N")
      Call .SetValue(col.C_ASSET_NET_VALUE_O, "ASSET_NET_VALUE_O")
      Call .SetValue(col.C_ASSET_NET_VALUE_N, "ASSET_NET_VALUE_N")
      Call .SetValue(col.C_POST_ACC_DIFF, "POST_ACC_DIFF")
   
      For i = 0 To rowCount - 1
         pData(col.C_NO) = i + 1
         pData(col.C_BUILD_NO) = .GetValue(col.C_BUILD_NO)
         pData(col.C_BUILD_NAME) = .GetValue(col.C_BUILD_NAME)
         pData(col.C_RECEIVE_DATE_N) = ThaiDate(.GetValue(col.C_RECEIVE_DATE_N))
         pData(col.C_USEFUL_LIFE_N) = .GetValue(col.C_USEFUL_LIFE_N)
         pData(col.C_QUANTITY) = 1
         pData(col.C_UNIT_SHORT_NAME) = .GetValue(col.C_UNIT_SHORT_NAME)
         pData(col.C_PRICE_N) = Format_Number(.GetValue(col.C_PRICE_N))
         pData(col.C_BUILD_EX_ID) = .GetValue(col.C_BUILD_EX_ID)
         pData(col.C_DEPREC_ACCR) = Format_Number(str$(val(UnFormat_Number(pData(col.C_PRICE_N))) / (val(pData(col.C_USEFUL_LIFE_N)) * 12)))
         pData(col.C_RECEIVE_DATE) = ThaiDate(.GetValue(col.C_RECEIVE_DATE))
         pData(col.C_USEFUL_LIFE) = .GetValue(col.C_USEFUL_LIFE)
         pData(col.C_PRICE) = Format_Number(.GetValue(col.C_PRICE))
         pData(col.C_DEPREC_VALUE_O) = Format_Number(.GetValue(col.C_DEPREC_VALUE_O))
         pData(col.C_DEPREC_VALUE_N) = Format_Number(.GetValue(col.C_DEPREC_VALUE_N))
         pData(col.C_DEVALUE_ACCR_O) = Format_Number(.GetValue(col.C_DEVALUE_ACCR_O))
         pData(col.C_DEVALUE_ACCR_N) = Format_Number(.GetValue(col.C_DEVALUE_ACCR_N))
         pData(col.C_ASSET_NET_VALUE_O) = Format_Number(.GetValue(col.C_ASSET_NET_VALUE_O))
         pData(col.C_ASSET_NET_VALUE_N) = Format_Number(.GetValue(col.C_ASSET_NET_VALUE_N))
         pData(col.C_POST_ACC_DIFF) = Format_Number(.GetValue(col.C_POST_ACC_DIFF))
         If pData(col.C_RECEIVE_DATE_N) = "" Then pData(col.C_RECEIVE_DATE_N) = pData(col.C_RECEIVE_DATE)
         mCArray.Add pData
      Next i
   End With
   txtPostAccDiff.Text = pData(col.C_POST_ACC_DIFF)
   txtAssetNetValue_O.Text = pData(col.C_ASSET_NET_VALUE_O)
   txtAssetNetValue_N.Text = pData(col.C_ASSET_NET_VALUE_N)
   txtDeprecValue_O.Text = pData(col.C_DEPREC_VALUE_O)
   txtDeprecValue_N.Text = pData(col.C_DEPREC_VALUE_N)
   txtDeValueACCR_O.Text = pData(col.C_DEVALUE_ACCR_O)
   txtDeValueACCR_N.Text = pData(col.C_DEVALUE_ACCR_N)
mCGridEX.Rebind
LoadGetAdjAssetBuildExDoc = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetAdjAssetBuildExDoc")
   Err.Raise gErrhandler.LastErrNo, "LoadGetAdjAssetBuildExDoc", gErrhandler.LastErrMsg
End Function





