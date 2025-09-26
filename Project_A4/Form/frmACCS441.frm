VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS441 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7725
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7725
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   76
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   75
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "ส่งข้อมูลเพื่อยืนยัน"
      Height          =   375
      Left            =   5550
      TabIndex        =   74
      Top             =   6720
      Width           =   1815
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   73
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   72
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   71
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   70
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   69
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6720
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลหลังการปรับปรุง"
         Height          =   990
         Left            =   90
         TabIndex        =   26
         Top             =   5220
         Width           =   11535
         Begin EMS.SmartTextBox txtDeValueACCR_O 
            Height          =   315
            Left            =   2160
            TabIndex        =   27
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
            TabIndex        =   28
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
            TabIndex        =   29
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
            TabIndex        =   30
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
         Begin EMS.SmartTextBox txtDeprecValue_N 
            Height          =   315
            Left            =   9360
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
         Begin EMS.SmartTextBox txtDeValueACCR_N 
            Height          =   315
            Left            =   3840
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
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเสื่อมสะสม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1125
            TabIndex        =   40
            Top             =   630
            Width           =   900
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ส่วนต่างค่าเสื่อมราคาสินทรัพย์ที่ลงบัญชีแล้ว"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   780
            TabIndex        =   39
            Top             =   270
            Width           =   2985
         End
         Begin VB.Label lblDepValue 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเสื่อมราคาสินทรัพย์รายเดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   5430
            TabIndex        =   38
            Top             =   270
            Width           =   2175
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "มูลค่าสุทธิ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6945
            TabIndex        =   37
            Top             =   630
            Width           =   660
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9120
            TabIndex        =   36
            Top             =   630
            Width           =   195
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3600
            TabIndex        =   35
            Top             =   630
            Width           =   195
         End
         Begin VB.Label lblDepValue 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   9120
            TabIndex        =   34
            Top             =   270
            Width           =   195
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   120
         TabIndex        =   59
         Top             =   6140
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   135
            Width           =   1900
            _ExtentX        =   3360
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
            Left            =   3480
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
            Left            =   6360
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   135
            Width           =   1905
            _ExtentX        =   3360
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
            Left            =   9420
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   67
            Top             =   195
            Width           =   435
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   66
            Top             =   195
            Width           =   645
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8460
            TabIndex        =   65
            Top             =   195
            Width           =   885
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   64
            Top             =   195
            Width           =   675
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสาร"
         Height          =   1650
         Left            =   90
         TabIndex        =   41
         Top             =   150
         Width           =   11535
         Begin VB.CommandButton cmdSearchHeader 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   4020
            TabIndex        =   45
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdRegDoc 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   4020
            TabIndex        =   44
            Top             =   560
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   8220
            Style           =   1  'Graphical
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   560
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   8220
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRegDocNo 
            Height          =   315
            Left            =   2340
            TabIndex        =   46
            Top             =   560
            Width           =   1650
            _ExtentX        =   2910
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
            TabIndex        =   47
            Top             =   560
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
            TabIndex        =   48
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
            TabIndex        =   49
            Top             =   1250
            Width           =   7470
            _ExtentX        =   13176
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   900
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
            TabIndex        =   51
            Top             =   210
            Width           =   1650
            _ExtentX        =   2910
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารปรับปรุงสินทรัพย์"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   180
            TabIndex        =   58
            Top             =   270
            Width           =   2085
         End
         Begin VB.Label lblRegType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1185
            TabIndex        =   57
            Top             =   960
            Width           =   1080
         End
         Begin VB.Label lblRegBuild 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงเอกสารลงทะเบียนคุม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   375
            TabIndex        =   56
            Top             =   620
            Width           =   1890
         End
         Begin VB.Label lblRegDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสารลงทะเบียนคุม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5175
            TabIndex        =   55
            Top             =   620
            Width           =   1800
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสารปรับปรุงสินทรัพย์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4935
            TabIndex        =   54
            Top             =   270
            Width           =   2040
         End
         Begin VB.Label lblReason 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สาเหตุที่ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1140
            TabIndex        =   53
            Top             =   1310
            Width           =   1125
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ : "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   10695
            TabIndex        =   52
            Top             =   240
            Width           =   600
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00E8EFE0&
         Height          =   1340
         Left            =   90
         TabIndex        =   1
         Top             =   3860
         Width           =   11535
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   285
            Left            =   10050
            TabIndex        =   17
            Top             =   960
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   285
            Left            =   10050
            TabIndex        =   16
            Top             =   680
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   285
            Left            =   10050
            TabIndex        =   15
            Top             =   680
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   285
            Left            =   10050
            TabIndex        =   14
            Top             =   215
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   2
            Left            =   3750
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   560
            Width           =   375
         End
         Begin VB.CommandButton cmdBuilding 
            Caption         =   "..."
            Height          =   315
            Left            =   9630
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   930
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   285
            Left            =   10050
            TabIndex        =   3
            Top             =   680
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.CommandButton cmdSurveyDetail 
            Caption         =   "รายละเอียดหมายเลขครุภัณฑ์"
            Height          =   315
            Left            =   4650
            TabIndex        =   2
            Top             =   910
            Width           =   2445
         End
         Begin EMS.SmartTextBox txtRecieveDate 
            Height          =   315
            Left            =   1410
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   560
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
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   910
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
            TabIndex        =   8
            Top             =   560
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
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   560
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
            TabIndex        =   10
            Top             =   560
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            TabIndex        =   11
            Top             =   910
            Width           =   1440
            _ExtentX        =   2540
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
         Begin EMS.SmartTextBox txtSurveyNo 
            Height          =   315
            Left            =   1410
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   195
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
         Begin EMS.SmartTextBox txtASurveyNane 
            Height          =   315
            Left            =   3600
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   195
            Width           =   5565
            _ExtentX        =   9816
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
         Begin VB.Label lblUnitPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อหน่วย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   25
            Top             =   970
            Width           =   960
         End
         Begin VB.Label lblReceiveDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตรวจรับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   24
            Top             =   620
            Width           =   885
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2460
            TabIndex        =   23
            Top             =   620
            Width           =   195
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6420
            TabIndex        =   22
            Top             =   620
            Width           =   195
         End
         Begin VB.Label lblUsefulLife 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "อายุการใช้งาน(ปี)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4545
            TabIndex        =   21
            Top             =   620
            Width           =   1200
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2910
            TabIndex        =   20
            Top             =   970
            Width           =   195
         End
         Begin VB.Label lblBuildNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   465
            TabIndex        =   19
            Top             =   260
            Width           =   840
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2730
            TabIndex        =   18
            Top             =   255
            Width           =   750
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2025
         Left            =   90
         TabIndex        =   68
         Top             =   1820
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
         FormatStyle(1)  =   "frmACCS441.frx":0000
         FormatStyle(2)  =   "frmACCS441.frx":015C
         FormatStyle(3)  =   "frmACCS441.frx":020C
         FormatStyle(4)  =   "frmACCS441.frx":02C0
         FormatStyle(5)  =   "frmACCS441.frx":0398
         FormatStyle(6)  =   "frmACCS441.frx":0450
         FormatStyle(7)  =   "frmACCS441.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS441.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS441"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS441"
Private Const SCREEN_ID = "ACCS441"
Private Const TITLE_NAME = "ปรับปรุงสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"

Private Const CALEN_REG_DOC = 0
Private Const CALEN_DOC_NO = 1
Private Const CALEN_RECIEVE = 2

Private Enum col
   C_NO
   C_SURVEY_TYPE_NAME
   C_ASSET_SURVEY_NAME
   C_RECEIVE_DATE_N
   C_USEFUL_LIFE_N
   C_QUANTITY
   C_UNIT_NAME
   C_PRICE_N
   C_TOTAL_PRICE
   C_SUM_DEPREC_VALUE_N
   C_ASSET_SURVEY_ID
   C_RECEIVE_DATE
   C_USEFUL_LIFE
   C_PRICE
   C_SUM_DEPREC_VALUE_O
   C_SUM_DEVALUE_ACCR_O
   C_SUM_DEVALUE_ACCR_N
   C_SUM_ASSET_NET_VALUE_O
   C_SUM_ASSET_NET_VALUE_N
   C_POST_ACC_DIFF
   C_SURVEY_TYPE_ID
   C_ASSET_SURVEY_CODE
   C_DEPREC_VALUE_O
   C_DEPREC_VALUE_N
   C_COUNT
End Enum

Private pData() As String

Private mAdjSurveyDocID As String

Private mRegDocID As String
Private mRegDocType As String

Private mQuantity As String
Private mDocStatus As String
Private mSurveyID As String
Private mSurveyNo As String
Private mSurveyName As String
Private mUsefullife As String
Private mPrice As String
Private mUnitID As String
Private mReceiveDate As String
Private mSurveyTypeName As String
Private mUnitName As String
Private lngTmpRow As Long

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private m_DocNo As String

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   mAdjSurveyDocID = ""
   iMode = Add
   Call SetMode(Me, iMode)
   dMode = Ready
   Call SetLocalMode(iMode)
   Call ClearGrid
   Call ClearDetail
   Call ClearHeader
   Call ClearSubDetail
   cmdSend.Enabled = False
   txtDocNO.SetFocus
   cmdSearchHeader.Enabled = False
   txtRegDocNo.Locked = False
   cmdRegDoc.Enabled = True
   cmdCalen(CALEN_DOC_NO).Enabled = True
   mskDate(CALEN_DOC_NO).Enabled = True
   txtReason.Locked = False
   lblStatus.Caption = "สถานะ : จัดทำเอกสารปรับปรุง"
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

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   dMode = Add
   Call SetLocalMode(dMode)
   Call ClearDetail
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSurveyDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS409_2

   Set frm = New frmACCS409_2

   frm.P_Service_Option = "S"
   frm.P_REG_DOC_ID = mRegDocID
   If dMode = Add Then
      frm.P_ASSET_ID = mSurveyID
      frm.P_PRICE = Unformat_Money(txtUnitPrice.Text)
   Else
      frm.P_ASSET_ID = mCArray(grdData.row, col.C_ASSET_SURVEY_ID)
      If mDocStatus <> "C" Then
         frm.P_PRICE = Unformat_Money(txtUnitPrice.Text)
      Else
         If Len(txtUnitPrice_N.Text) > 0 Then
            frm.P_PRICE = Unformat_Money(txtUnitPrice_N.Text)
         Else
            frm.P_PRICE = Unformat_Money(txtUnitPrice.Text)
         End If
      End If
   End If
   frm.show vbModal

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSurveyDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBuilding_Click()
'On Error GoTo ErrHandle
'Dim frm As frmACCS409_1
'Set frm = New frmACCS409_1
'   Load frm
'
'   frm.P_REG_DOC_TYPE_L = mRegDocType
'   frm.P_REG_DOC_NO_L = txtRegDocNo.Text
'
'
'   frm.show vbModal
'   If frm.P_SELECTED Then
'      mSurveyNo = frm.P_OFF_EQ_NO
'      txtSurveyNo.Text = mSurveyNo
'      mSurveyID = frm.P_OFF_EQ_ID
'      mSurveyName = frm.P_OFF_EQ_NAME
'      mUsefullife = frm.P_USEFUL_LIFE
'      mPrice = frm.P_PRICE
'      mUnitID = frm.P_UNIT_ID
'      mSurveyTypeName = frm.P_OFF_EQ_TYPE_NAME
'      mQuantity = frm.P_QUANTITY
'      mReceiveDate = frm.P_RECEIVE_DATE
'      mUnitName = frm.P_UNIT_SHORT_NAME
'
'      txtASurveyNane.Text = mSurveyName
'      txtRecieveDate.Text = mReceiveDate
'      txtUsefulLife.Text = mUsefullife
'      txtUnitPrice.Text = mPrice
'      mskDate(CALEN_RECIEVE).Text = gConstMskDate
'      txtUsefulLife_N.Text = ""
'      txtUnitPrice_N.Text = ""
'      cmdSurveyDetail.Enabled = True
'   End If
'
'BEFORE_EXIT:
'   Unload frm
'   If Not frm Is Nothing Then Set frm = Nothing
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdBuilding_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      iMode = Initial
      Call SetMode(Me, iMode)
      Call ClearGrid
      Call ClearDetail
      Call ClearHeader
      Call ClearSubDetail
      lblStatus.Caption = "สถานะ : "
   ElseIf iMode = Edit Then
      txtDocNO.Text = m_DocNo
      iMode = Ready
      Call SetMode(Me, iMode)
      If Not A4_GetAdjSurveyDoc Then GoTo BEFORE_EXIT
      cmdSend.Enabled = cBoolTag(cmdSend.tag)
   End If
   cmdSearchHeader.Enabled = cBoolTag(cmdSearchHeader.tag)
   txtRegDocNo.Locked = True
   cmdRegDoc.Enabled = False
   dMode = Initial
   cmdCalen(CALEN_DOC_NO).Enabled = False
   mskDate(CALEN_DOC_NO).Enabled = False
   txtReason.Locked = True
   Call SetLocalMode(dMode)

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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   dMode = Ready
   Call SetLocalMode(dMode)
   Call grdData_RowColChange(grdData.row, 1)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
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
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
   
   If Not A4_DelAdjSurveyDoc Then GoTo BEFORE_EXIT
   iMode = Initial
   Call SetMode(Me, iMode)
   dMode = Initial
   Call SetLocalMode(dMode)
   Call ClearGrid
   Call ClearDetail
   Call ClearHeader
   Call ClearSubDetail
   cmdSend.Enabled = False
   cmdSearchHeader.Enabled = True
   txtRegDocNo.Locked = True
   cmdRegDoc.Enabled = False
   cmdCalen(CALEN_DOC_NO).Enabled = False
   mskDate(CALEN_DOC_NO).Enabled = False
   txtReason.Locked = True
   mLock.UnlockUI
   txtDocNO.SetFocus
   lblStatus.Caption = "สถานะ : "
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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการครุภัณฑ์ "), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT

   If Not (grdData.row < 0) And Not (grdData.row > grdData.ItemCount) Then
      mCArray.Remove (grdData.row)
   End If
   mCGridEX.Rebind
   dMode = Ready
   Call SetLocalMode(dMode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   m_DocNo = txtDocNO.Text
   iMode = Edit
   Call SetMode(Me, iMode)
   dMode = Ready
   Call SetLocalMode(dMode)
   cmdSend.Enabled = False
   cmdSearchHeader.Enabled = False
   cmdRegDoc.Enabled = True
   txtRegDocNo.Locked = False
   txtReason.Locked = False
   cmdCalen(CALEN_DOC_NO).Enabled = True
   mskDate(CALEN_DOC_NO).Enabled = True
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   Dim i As Long

   lngTmpRow = grdData.row

   'If Not ValidateDetail Then GoTo BEFORE_EXIT

   If grdData.rowCount > 1 Then
      If mskDate(CALEN_RECIEVE).Text <> gConstMskDate Then
         If mskDate(CALEN_RECIEVE).Text <> txtRecieveDate.Text Then
            Call GetResMsg(0, "วันที่ตรวจรับของทุกครุภัณฑ์ จะถูกปรับปรุงให้เป็นวันเดียวกันทั้งหมด", , , MSG_TITLE_INFORMATION)
            For i = 1 To grdData.rowCount
               mCArray(i, col.C_RECEIVE_DATE_N) = mskDate(CALEN_RECIEVE).Text
            Next i
         End If
      Else
         For i = 1 To grdData.rowCount
            mCArray(i, col.C_RECEIVE_DATE_N) = txtRecieveDate.Text
         Next i
      End If
   End If
   
   If mskDate(CALEN_RECIEVE).Text <> gConstMskDate Then
      mReceiveDate = mskDate(CALEN_RECIEVE).Text
   Else
      mReceiveDate = txtRecieveDate.Text
   End If
   If Trim$(txtUsefulLife_N.Text) <> "" Then
      mUsefullife = Trim$(txtUsefulLife_N.Text)
   Else
      mUsefullife = Trim$(txtUsefulLife.Text)
   End If
   If Trim(txtUnitPrice_N.Text) <> "" Then
      mPrice = UnFormat_Number(txtUnitPrice_N.Text)
   Else
      mPrice = txtUnitPrice.Text
   End If
   mCArray(grdData.row, col.C_RECEIVE_DATE) = txtRecieveDate.Text
   mCArray(grdData.row, col.C_USEFUL_LIFE) = txtUsefulLife.Text
   mCArray(grdData.row, col.C_PRICE) = txtUnitPrice.Text
   mCArray(grdData.row, col.C_ASSET_SURVEY_ID) = mSurveyID
   mCArray(grdData.row, col.C_ASSET_SURVEY_CODE) = mSurveyNo
   mCArray(grdData.row, col.C_ASSET_SURVEY_NAME) = mSurveyName
   mCArray(grdData.row, col.C_PRICE_N) = Format_Number(mPrice)
   mCArray(grdData.row, col.C_TOTAL_PRICE) = Format_Number(str$(val(mCArray(grdData.row, col.C_QUANTITY) * val(UnFormat_Number(mCArray(grdData.row, col.C_PRICE_N))))))

   If val(UnFormat_Number(mPrice)) <> 0 And val(mUsefullife) <> 0 Then
      mCArray(grdData.row, col.C_DEPREC_VALUE_N) = Format_Number(str$(val(UnFormat_Number(mPrice)) / (val(mUsefullife) * 12)))
      mCArray(grdData.row, col.C_SUM_DEPREC_VALUE_N) = Format_Number(str$(val(UnFormat_Number(mPrice)) / (val(mUsefullife) * 12)))
 
      mCArray(grdData.row, col.C_DEPREC_VALUE_O) = Format_Number(str$(val(UnFormat_Number(txtUnitPrice.Text)) / (val(Trim$(txtUsefulLife.Text)) * 12)))
      mCArray(grdData.row, col.C_SUM_DEPREC_VALUE_O) = Format_Number(str$(val(UnFormat_Number(txtUnitPrice.Text)) / (val(Trim$(txtUsefulLife.Text)) * 12)))
   Else
      mCArray(grdData.row, col.C_DEPREC_VALUE_N) = 0
      mCArray(grdData.row, col.C_SUM_DEPREC_VALUE_N) = 0

      mCArray(grdData.row, col.C_DEPREC_VALUE_O) = 0
      mCArray(grdData.row, col.C_SUM_DEPREC_VALUE_O) = 0
   End If

   mCArray(grdData.row, col.C_RECEIVE_DATE_N) = mReceiveDate
   mCArray(grdData.row, col.C_USEFUL_LIFE_N) = mUsefullife

   mCGridEX.Rebind
   grdData.row = lngTmpRow
   If grdData.row = 1 Then
      Call grdData_RowColChange(1, 1)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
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

Private Sub cmdRegDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim frm As frmACCS439s
   Set frm = New frmACCS439s

   frm.P_DOC_STATUS = "C"
   frm.show vbModal
   mRegDocID = ""
   mRegDocType = ""
   If frm.P_SELECTED Then
      txtRegDocNo.Text = frm.P_REG_DOC_NO
      mRegDocID = frm.P_REG_DOC_ID
      If txtRegDocNo.Text <> "" Then
         If Not A4_GetRegSurveyDoc Then
            Call GetResMsg(0, GetMsg(No_Data_Found, lblRegBuild.Caption), , vbInformation)
            txtRegDocNo.Text = ""
            mLock.UnlockUI
            If txtRegDocNo.Enabled And txtRegDocNo.Visible Then txtRegDocNo.SetFocus
            GoTo BEFORE_EXIT
         End If
         If iMode = Add Then
            dMode = Ready
            Call SetLocalMode(dMode)
         End If
      End If
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRegDoc_Click")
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

   If iMode = Add Then
      If Not validateData Then GoTo BEFORE_EXIT
      If Not ValidateDetail Then
         dMode = Ready
         SetLocalMode (dMode)
         GoTo BEFORE_EXIT
      End If
      If Not A4_InsAdjSurveyDoc Then GoTo BEFORE_EXIT
      If Not A4_GetAdjSurveyDoc Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not validateData Then GoTo BEFORE_EXIT
      If Not ValidateDetail Then
         dMode = Ready
         SetLocalMode (dMode)
         GoTo BEFORE_EXIT
      End If
      If Not A4_UpdAdjSurveyDoc Then GoTo BEFORE_EXIT
      If Not A4_GetAdjSurveyDoc Then GoTo BEFORE_EXIT
   End If
   cmdSend.Enabled = cBoolTag(cmdSend.tag)
   iMode = Ready
   Call SetMode(Me, iMode)
   cmdSearchHeader.Enabled = cBoolTag(cmdSearchHeader.tag)
   cmdRegDoc.Enabled = False
   txtRegDocNo.Locked = True
   txtReason.Locked = True
   dMode = Initial
   cmdCalen(CALEN_DOC_NO).Enabled = False
   mskDate(CALEN_DOC_NO).Enabled = False
   Call SetLocalMode(dMode)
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

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle

   If Not ValidateDetail Then GoTo BEFORE_EXIT

   pData(col.C_NO) = grdData.row + 1
   pData(col.C_SURVEY_TYPE_NAME) = mSurveyTypeName
   pData(col.C_ASSET_SURVEY_ID) = mSurveyID
   pData(col.C_ASSET_SURVEY_CODE) = mSurveyNo
   pData(col.C_ASSET_SURVEY_NAME) = mSurveyName
   pData(col.C_PRICE) = mPrice
   pData(col.C_RECEIVE_DATE) = mReceiveDate
   pData(col.C_USEFUL_LIFE) = mUsefullife
   pData(col.C_UNIT_NAME) = mUnitName
   pData(col.C_QUANTITY) = mQuantity

   If mskDate(CALEN_RECIEVE).Text <> gConstMskDate Then mReceiveDate = mskDate(CALEN_RECIEVE).Text
   If Trim$(txtUsefulLife_N.Text) <> "" Then mUsefullife = Trim$(txtUsefulLife_N.Text)
   'If UnFormat_Number(txtUnitPrice_N.Text) <> UnFormat_Number("") Then mPrice = txtUnitPrice_N.Text

   If Trim(txtUnitPrice_N.Text) <> "" Then
      mPrice = UnFormat_Number(txtUnitPrice_N.Text)
   Else
      mPrice = txtUnitPrice.Text
   End If

   pData(col.C_PRICE_N) = mPrice
   pData(col.C_RECEIVE_DATE_N) = mReceiveDate
   pData(col.C_USEFUL_LIFE_N) = mUsefullife
   pData(col.C_TOTAL_PRICE) = Format_Number(str$(val(pData(col.C_QUANTITY) * val(UnFormat_Number(pData(col.C_PRICE_N))))))

   If val(UnFormat_Number(mPrice)) <> 0 And val(mUsefullife) <> 0 Then
      pData(col.C_DEPREC_VALUE_N) = Format_Number(str$(val(UnFormat_Number(mPrice)) / (val(mUsefullife) * 12)))
      pData(col.C_SUM_DEPREC_VALUE_N) = Format_Number(str$(val(UnFormat_Number(mPrice)) / (val(mUsefullife) * 12)))
   Else
      pData(col.C_DEPREC_VALUE_N) = 0
      pData(col.C_SUM_DEPREC_VALUE_N) = 0
   End If

   pData(col.C_SUM_DEPREC_VALUE_O) = ""
   pData(col.C_SUM_DEVALUE_ACCR_O) = ""
   pData(col.C_SUM_DEVALUE_ACCR_N) = ""
   pData(col.C_SUM_ASSET_NET_VALUE_O) = ""
   pData(col.C_SUM_ASSET_NET_VALUE_N) = ""
   pData(col.C_POST_ACC_DIFF) = ""
   mCArray.Add pData
   mCGridEX.Rebind
   grdData.row = grdData.rowCount

   Call ClearDetail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCS441s
   If Not mLock.lockUI Then
      Exit Sub
   End If

Set frm = New frmACCS441s

   frm.show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtDocNO.Text = frm.P_DOC_NO
   If Not A4_GetAdjSurveyDoc Then GoTo BEFORE_EXIT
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
   Dim frm As frmACCS441s
   If Not mLock.lockUI Then
      Exit Sub
   End If

Set frm = New frmACCS441s

   frm.show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtDocNO.Text = frm.P_DOC_NO
   If Not A4_GetAdjSurveyDoc Then GoTo BEFORE_EXIT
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

Private Sub cmdSend_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If MsgBox("ต้องการส่งข้อมูลเพื่อยืนยันปรับปรุงสินทรัพย์ กลุ่มครุภัณฑ์สำรวจหรือไม่", _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
   If Not SendAdjAssetDoc Then GoTo BEFORE_EXIT
   If Not A4_GetAdjSurveyDoc Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSend_Click")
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
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdSearchHeader.tag = "SEARCH"
   cmdSend.tag = "SEND"

   Call LoadInterface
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
   txtRegDocNo.Locked = True
   cmdRegDoc.Enabled = False
   cmdCalen(CALEN_DOC_NO).Enabled = False
   cmdCalen(CALEN_RECIEVE).Enabled = False
   cmdCalen(CALEN_REG_DOC).Enabled = False
   mskDate(CALEN_DOC_NO).Enabled = False
   mskDate(CALEN_RECIEVE).Enabled = False
   mskDate(CALEN_REG_DOC).Enabled = False
   txtReason.Locked = True
   cmdSend.Enabled = False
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทครุภัณฑ์", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน(ปี)", 12, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 14, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 14, jgexAlignRight)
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
   Set frmACCS441 = Nothing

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
      If grdData.row < 0 Then GoTo BEFORE_EXIT

      mSurveyID = mCArray(grdData.row, col.C_ASSET_SURVEY_ID)
      mSurveyNo = mCArray(grdData.row, col.C_ASSET_SURVEY_CODE)
      mSurveyName = mCArray(grdData.row, col.C_ASSET_SURVEY_NAME)
      mUsefullife = mCArray(grdData.row, col.C_USEFUL_LIFE_N)
      mPrice = mCArray(grdData.row, col.C_PRICE_N)
      mReceiveDate = mCArray(grdData.row, col.C_RECEIVE_DATE_N)
      mUnitName = mCArray(grdData.row, col.C_UNIT_NAME)
      mQuantity = mCArray(grdData.row, col.C_QUANTITY)

      txtSurveyNo.Text = mSurveyNo
      txtASurveyNane.Text = mSurveyName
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

      txtAssetNetValue_O.Text = mCArray(grdData.row, col.C_SUM_ASSET_NET_VALUE_O)
      txtAssetNetValue_N.Text = mCArray(grdData.row, col.C_SUM_ASSET_NET_VALUE_N)
      txtDeprecValue_O.Text = mCArray(grdData.row, col.C_SUM_DEPREC_VALUE_O)
      txtDeprecValue_N.Text = mCArray(grdData.row, col.C_SUM_DEPREC_VALUE_N)
      txtDeValueACCR_O.Text = mCArray(grdData.row, col.C_SUM_DEVALUE_ACCR_O)
      txtDeValueACCR_N.Text = mCArray(grdData.row, col.C_SUM_DEVALUE_ACCR_N)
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

Private Function A4_InsAdjSurveyDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sServiceName As String
   Dim i As Long
   Dim cls As clsPipeData
   A4_InsAdjSurveyDoc = False

   sServiceName = "A4_InsAdjSurveyDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtDocNO.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(CALEN_DOC_NO).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_SURVEY_DOC_ID", mRegDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_REASON", txtReason.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", grdData.rowCount) Then GoTo BEFORE_EXIT
   For i = 1 To grdData.rowCount
      If Not SASDAddVar_Array(gSaSc, pSASD, "ASSET_SURVEY_ID", mCArray(i, col.C_ASSET_SURVEY_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RECEIVE_DATE_N", DateDMY2YMD(mCArray(i, col.C_RECEIVE_DATE_N)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RECEIVE_DATE_O", DateDMY2YMD(mCArray(i, col.C_RECEIVE_DATE)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "USEFUL_LIFE_N", mCArray(i, col.C_USEFUL_LIFE_N), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "USEFUL_LIFE_O", mCArray(i, col.C_USEFUL_LIFE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE_N", UnFormat_Number(mCArray(i, col.C_PRICE_N)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE_O", UnFormat_Number(mCArray(i, col.C_PRICE)), i - 1) Then GoTo BEFORE_EXIT
   Next i
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   Dim retCode As Long
   Dim retMsg As String

   If Not SASDShow_Return_Insert(gSaSc, rcode, retCode, retMsg) Then
      'If retCode = RET_DUPLICATE_DATA Then
         mLock.UnlockUI
         txtDocNO.SetFocus
         GoTo BEFORE_EXIT
      'End If
   End If

   mAdjSurveyDocID = SASDGetValue(gSaSc, rcode, "ADJ_SURVEY_DOC_ID")

A4_InsAdjSurveyDoc = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A4_InsAdjSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_InsAdjSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Function A4_UpdAdjSurveyDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sServiceName As String
   Dim i As Long
   Dim cls As clsPipeData
   A4_UpdAdjSurveyDoc = False

   sServiceName = "A4_UpdAdjSurveyDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtDocNO.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(CALEN_DOC_NO).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_SURVEY_DOC_ID", mRegDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_SURVEY_DOC_ID", mAdjSurveyDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_REASON", txtReason.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", grdData.rowCount) Then GoTo BEFORE_EXIT
   For i = 1 To grdData.rowCount
      If Not SASDAddVar_Array(gSaSc, pSASD, "ASSET_SURVEY_ID", mCArray(i, col.C_ASSET_SURVEY_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RECEIVE_DATE_N", DateDMY2YMD(mCArray(i, col.C_RECEIVE_DATE_N)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RECEIVE_DATE_O", DateDMY2YMD(mCArray(i, col.C_RECEIVE_DATE)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "USEFUL_LIFE_N", mCArray(i, col.C_USEFUL_LIFE_N), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "USEFUL_LIFE_O", mCArray(i, col.C_USEFUL_LIFE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE_N", UnFormat_Number(mCArray(i, col.C_PRICE_N)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE_O", UnFormat_Number(mCArray(i, col.C_PRICE)), i - 1) Then GoTo BEFORE_EXIT

      'If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE_N", "0.00", i - 1) Then GoTo BEFORE_EXIT
      'If Not SASDAddVar_Array(gSaSc, pSASD, "USEFUL_LIFE_N", "0", i - 1) Then GoTo BEFORE_EXIT
   Next i
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   A4_UpdAdjSurveyDoc = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A4_UpdAdjSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_UpdAdjSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Function SendAdjAssetDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long

   Dim sServiceName As String
   SendAdjAssetDoc = False

   sServiceName = "A4_SendAdjAssetDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_ASSET_DOC_ID", mAdjSurveyDocID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   SendAdjAssetDoc = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SendAdjAssetDoc")
   Err.Raise gErrhandler.LastErrNo, "SendAdjAssetDoc", gErrhandler.LastErrMsg
End Function

Private Function A4_GetRegSurveyDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim lngSout As Long
   Dim sServiceName As String
   Dim i As Long

   Dim cls As clsPipeData
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   A4_GetRegSurveyDoc = False

   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "A4_GetRegSurveyDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtRegDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", "C") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, lngSout, , , False) Then GoTo BEFORE_EXIT

   txtRegDocNo.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mskDate(CALEN_REG_DOC).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"))
   mRegDocType = SASDGetValue(gSaSc, lngSout, "DOC_TYPE")
   If mRegDocType = A4_DOC_TYPE_01 Then
      txtDocType.Text = A4_DOC_TYPE_01_DESC
   ElseIf mRegDocType = A4_DOC_TYPE_02 Then
      txtDocType.Text = A4_DOC_TYPE_02_DESC
   ElseIf mRegDocType = A4_DOC_TYPE_03 Then
      txtDocType.Text = A4_DOC_TYPE_03_DESC
   End If

   mRegDocID = SASDGetValue(gSaSc, lngSout, "REG_SURVEY_DOC_ID")
   mReceiveDate = SASDGetValue(gSaSc, lngSout, "RECEIVE_DATE")

   'Get Details
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_DTL_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_DTL_COUNT"))

   Set cls = New clsPipeData

   With cls
      If Not .init(gSaSc, columnpipe, lngRowCount, col.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(col.C_SURVEY_TYPE_NAME, "SURVEY_TYPE_NAME")
      Call .SetValue(col.C_ASSET_SURVEY_ID, "ASSET_SURVEY_ID")
      Call .SetValue(col.C_ASSET_SURVEY_CODE, "ASSET_SURVEY_CODE")
      Call .SetValue(col.C_ASSET_SURVEY_NAME, "ASSET_SURVEY_NAME")
      Call .SetValue(col.C_QUANTITY, "QUANTITY")
      Call .SetValue(col.C_UNIT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(col.C_USEFUL_LIFE, "USEFUL_LIFE")
      Call .SetValue(col.C_PRICE, "PRICE")

      For i = 1 To lngRowCount
         pData(col.C_NO) = i
         pData(col.C_ASSET_SURVEY_ID) = .GetValue(col.C_ASSET_SURVEY_ID)
         pData(col.C_ASSET_SURVEY_CODE) = .GetValue(col.C_ASSET_SURVEY_CODE)
         pData(col.C_ASSET_SURVEY_NAME) = .GetValue(col.C_ASSET_SURVEY_NAME)
         pData(col.C_SURVEY_TYPE_NAME) = .GetValue(col.C_SURVEY_TYPE_NAME)
         mUsefullife = .GetValue(col.C_USEFUL_LIFE)
         mQuantity = .GetValue(col.C_QUANTITY)
         mPrice = .GetValue(col.C_PRICE)
         pData(col.C_UNIT_NAME) = .GetValue(col.C_UNIT_NAME)

         pData(col.C_QUANTITY) = Format_Number(mQuantity, 0)
         pData(col.C_RECEIVE_DATE) = modDate.ThaiDate(mReceiveDate)
         pData(col.C_RECEIVE_DATE_N) = modDate.ThaiDate(mReceiveDate)
         pData(col.C_USEFUL_LIFE) = mUsefullife
         pData(col.C_USEFUL_LIFE_N) = mUsefullife

         pData(col.C_PRICE) = modUtil.Format_Number(mPrice, 2, True)
         pData(col.C_PRICE_N) = modUtil.Format_Number(mPrice, 2, True)
         pData(col.C_TOTAL_PRICE) = Format_Number(str$(val(pData(col.C_QUANTITY) * val(UnFormat_Number(pData(col.C_PRICE_N))))))

         If val(UnFormat_Number(mPrice)) <> 0 And val(mUsefullife) <> 0 Then
            pData(col.C_DEPREC_VALUE_N) = Format_Number(str$(val(UnFormat_Number(mPrice)) / (val(mUsefullife) * 12)))
            pData(col.C_SUM_DEPREC_VALUE_N) = Format_Number(str$(val(UnFormat_Number(mPrice)) / (val(mUsefullife) * 12)))

            pData(col.C_DEPREC_VALUE_O) = Format_Number(str$(val(UnFormat_Number(mPrice)) / (val(mUsefullife) * 12)))
            pData(col.C_SUM_DEPREC_VALUE_O) = Format_Number(str$(val(UnFormat_Number(mPrice)) / (val(mUsefullife) * 12)))
         Else
            pData(col.C_DEPREC_VALUE_N) = 0
            pData(col.C_SUM_DEPREC_VALUE_N) = 0

            pData(col.C_DEPREC_VALUE_O) = 0
            pData(col.C_SUM_DEPREC_VALUE_O) = 0
         End If

         'pData(col.C_SUM_DEPREC_VALUE_O) = ""
         pData(col.C_SUM_DEVALUE_ACCR_O) = ""
         pData(col.C_SUM_DEVALUE_ACCR_N) = ""
         pData(col.C_SUM_ASSET_NET_VALUE_O) = ""
         pData(col.C_SUM_ASSET_NET_VALUE_N) = ""
         pData(col.C_POST_ACC_DIFF) = ""

         mCArray.Add pData

      Next i

   End With

   mCGridEX.Rebind
   grdData.row = grdData.rowCount

   A4_GetRegSurveyDoc = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, lngSout)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_GetRegSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_GetRegSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Function GetData(strRecord() As String, ByRef Index As Integer) As String
On Error GoTo ErrHandle
   Dim strData As String
   strData = strRecord(Index)
   Index = Index + 1
   GetData = strData
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function A4_GetAdjSurveyDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sServiceName As String
   Dim rowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   A4_GetAdjSurveyDoc = False
   Set cls = New clsPipeData
   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "A4_GetAdjSurveyDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNO.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   mAdjSurveyDocID = SASDGetValue(gSaSc, rcode, "ADJ_SURVEY_DOC_ID")
   txtDocNO.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   mskDate(CALEN_DOC_NO).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   txtRegDocNo.Text = SASDGetValue(gSaSc, rcode, "REG_DOC_NO")

   mDocStatus = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   mskDate(CALEN_REG_DOC).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "REG_DOC_DATE"))
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")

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
         lblStatus.Caption = "สถานะ : " & A4_DOC_STATUS_O_DESC
      Case "S"
         lblStatus.Caption = "สถานะ : " & A4_DOC_STATUS_S_DESC
      Case "C"
         lblStatus.Caption = "สถานะ : " & A4_DOC_STATUS_C_DESC
      Case "N"
         lblStatus.Caption = "สถานะ : " & A4_DOC_STATUS_N_DESC
      Case Else:
         lblStatus.Caption = "สถานะ : "
   End Select

   txtReason.Text = SASDGetValue(gSaSc, rcode, "ADJ_REASON")
   rowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   ReDim pData(col.C_COUNT) As String
   With cls
      Call .init(gSaSc, columnpipe, rowCount, col.C_COUNT, rcode)
      Call .SetValue(col.C_SURVEY_TYPE_NAME, "SURVEY_TYPE_NAME")
      Call .SetValue(col.C_ASSET_SURVEY_CODE, "ASSET_SURVEY_CODE")
      Call .SetValue(col.C_ASSET_SURVEY_NAME, "ASSET_SURVEY_NAME")
      Call .SetValue(col.C_RECEIVE_DATE_N, "RECEIVE_DATE_N")
      Call .SetValue(col.C_USEFUL_LIFE_N, "USEFUL_LIFE_N")
      Call .SetValue(col.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(col.C_PRICE_N, "UNIT_PRICE_N")
      Call .SetValue(col.C_ASSET_SURVEY_ID, "ASSET_SURVEY_ID")
      Call .SetValue(col.C_RECEIVE_DATE, "RECEIVE_DATE_O")
      Call .SetValue(col.C_USEFUL_LIFE, "USEFUL_LIFE_O")
      Call .SetValue(col.C_PRICE, "UNIT_PRICE_O")
      Call .SetValue(col.C_QUANTITY, "QUANTITY")
      Call .SetValue(col.C_DEPREC_VALUE_O, "DEPREC_VALUE_O")
      Call .SetValue(col.C_DEPREC_VALUE_N, "DEPREC_VALUE_N")
      Call .SetValue(col.C_SUM_DEPREC_VALUE_O, "DEPREC_VALUE_O")
      Call .SetValue(col.C_SUM_DEPREC_VALUE_N, "DEPREC_VALUE_N")
      Call .SetValue(col.C_SUM_DEVALUE_ACCR_O, "DEVALUE_ACCR_O")
      Call .SetValue(col.C_SUM_DEVALUE_ACCR_N, "DEVALUE_ACCR_N")
      Call .SetValue(col.C_SUM_ASSET_NET_VALUE_O, "ASSET_NET_VALUE_O")
      Call .SetValue(col.C_SUM_ASSET_NET_VALUE_N, "ASSET_NET_VALUE_N")
      Call .SetValue(col.C_POST_ACC_DIFF, "POST_ACC_DIFF")

      For i = 0 To rowCount - 1
         pData(col.C_NO) = i + 1
         pData(col.C_SURVEY_TYPE_NAME) = .GetValue(col.C_SURVEY_TYPE_NAME)
         pData(col.C_ASSET_SURVEY_CODE) = .GetValue(col.C_ASSET_SURVEY_CODE)
         pData(col.C_ASSET_SURVEY_NAME) = .GetValue(col.C_ASSET_SURVEY_NAME)
         pData(col.C_RECEIVE_DATE_N) = ThaiDate(.GetValue(col.C_RECEIVE_DATE_N))
         pData(col.C_USEFUL_LIFE_N) = .GetValue(col.C_USEFUL_LIFE_N)
         pData(col.C_QUANTITY) = .GetValue(col.C_QUANTITY)
         pData(col.C_UNIT_NAME) = .GetValue(col.C_UNIT_NAME)
         pData(col.C_PRICE_N) = Format_Number(.GetValue(col.C_PRICE_N))
         pData(col.C_TOTAL_PRICE) = Format_Number(str$(val(pData(col.C_QUANTITY) * val(UnFormat_Number(pData(col.C_PRICE_N))))))
         pData(col.C_ASSET_SURVEY_ID) = .GetValue(col.C_ASSET_SURVEY_ID)
         pData(col.C_RECEIVE_DATE) = ThaiDate(.GetValue(col.C_RECEIVE_DATE))
         pData(col.C_USEFUL_LIFE) = .GetValue(col.C_USEFUL_LIFE)
         pData(col.C_PRICE) = Format_Number(.GetValue(col.C_PRICE))
         pData(col.C_DEPREC_VALUE_O) = Format_Number(.GetValue(col.C_DEPREC_VALUE_O))
         pData(col.C_DEPREC_VALUE_N) = Format_Number(.GetValue(col.C_DEPREC_VALUE_N))
         pData(col.C_SUM_DEPREC_VALUE_O) = Format_Number(.GetValue(col.C_SUM_DEPREC_VALUE_O))
         'pData(COL.C_SUM_DEPREC_VALUE_N) = Format_Number(.GetValue(COL.C_SUM_DEPREC_VALUE_N))

         If val(UnFormat_Number(pData(col.C_PRICE_N))) <> 0 And val(pData(col.C_USEFUL_LIFE_N)) <> 0 Then
            pData(col.C_SUM_DEPREC_VALUE_N) = Format_Number(str$(val(UnFormat_Number(pData(col.C_PRICE_N))) / (val(pData(col.C_USEFUL_LIFE_N)) * 12)))
         Else
            pData(col.C_SUM_DEPREC_VALUE_N) = 0
         End If

         pData(col.C_SUM_DEVALUE_ACCR_O) = Format_Number(.GetValue(col.C_SUM_DEVALUE_ACCR_O))
         pData(col.C_SUM_DEVALUE_ACCR_N) = Format_Number(.GetValue(col.C_SUM_DEVALUE_ACCR_N))
         pData(col.C_SUM_ASSET_NET_VALUE_O) = Format_Number(.GetValue(col.C_SUM_ASSET_NET_VALUE_O))
         pData(col.C_SUM_ASSET_NET_VALUE_N) = Format_Number(.GetValue(col.C_SUM_ASSET_NET_VALUE_N))
         pData(col.C_POST_ACC_DIFF) = Format_Number(.GetValue(col.C_POST_ACC_DIFF))
         If pData(col.C_RECEIVE_DATE_N) = "" Then pData(col.C_RECEIVE_DATE_N) = pData(col.C_RECEIVE_DATE)
         mCArray.Add pData
      Next i
   End With

   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   mRegDocID = SASDGetValue(gSaSc, rcode, "REG_SURVEY_DOC_ID")
   txtPostAccDiff.Text = pData(col.C_POST_ACC_DIFF)
   txtAssetNetValue_O.Text = pData(col.C_SUM_ASSET_NET_VALUE_O)
   txtAssetNetValue_N.Text = pData(col.C_SUM_ASSET_NET_VALUE_N)
   txtDeValueACCR_O.Text = pData(col.C_SUM_DEPREC_VALUE_O)
   txtDeValueACCR_N.Text = pData(col.C_SUM_DEPREC_VALUE_N)
   txtDeprecValue_O.Text = pData(col.C_SUM_DEVALUE_ACCR_O)
   txtDeprecValue_N.Text = pData(col.C_SUM_DEVALUE_ACCR_N)
   mCGridEX.Rebind
   A4_GetAdjSurveyDoc = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A4_GetAdjSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_GetAdjSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Function A4_DelAdjSurveyDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sServiceName As String
   A4_DelAdjSurveyDoc = False

   sServiceName = "A4_DelAdjSurveyDoc"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ADJ_SURVEY_DOC_ID", mAdjSurveyDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

A4_DelAdjSurveyDoc = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A4_DelAdjSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_DelAdjSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   Call ClearGrid
   Call ClearDetail
   Call ClearSubDetail
   mskDate(CALEN_DOC_NO).Text = gConstMskDate
   txtRegDocNo.Text = ""
   mskDate(CALEN_REG_DOC).Text = gConstMskDate
   txtReason.Text = ""
   iMode = Initial
   cmdSend.Enabled = False
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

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

   If Not A4_GetAdjSurveyDoc Then
      Call GetResMsg(0, GetMsg(No_Data_Found, lblDocNo.Caption), , vbInformation)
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

Private Sub txtRegDocNo_Change()
On Error GoTo ErrHandle
   mskDate(CALEN_REG_DOC).Text = gConstMskDate
   mRegDocType = ""
   txtDocType.Text = ""
   mRegDocID = ""
   Call ClearGrid
   Call ClearDetail
   If iMode = Add Then
      dMode = Ready
      Call SetLocalMode(dMode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRegDocNo_Change")
   Err.Raise gErrhandler.LastErrNo, "txtRegDocNo_Change", gErrhandler.LastErrMsg
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle

   Dim enErrType As Enum_ErrorType
   
   validateData = False

   If Len(txtDocNO.Text) <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation)
      mLock.UnlockUI
      Call CtrlSetFocus(txtDocNO)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CALEN_DOC_NO).Text, lblDocDate.Caption, True, True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(mskDate(CALEN_DOC_NO))
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtRegDocNo.Text) <= 0 And mRegDocID = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRegBuild.Caption), , vbExclamation)
      mLock.UnlockUI
      Call CtrlSetFocus(txtRegDocNo)
      GoTo BEFORE_EXIT
   ElseIf mRegDocID = "" Then
      If Not A4_GetRegSurveyDoc Then
         Call GetResMsg(0, GetMsg(No_Data_Found, lblRegBuild.Caption), , vbInformation)
         txtRegDocNo.Text = ""
         mLock.UnlockUI
         Call CtrlSetFocus(txtRegDocNo)
         GoTo BEFORE_EXIT
      End If
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(CALEN_REG_DOC), mskDate(CALEN_DOC_NO), "วันที่เอกสารลงทะเบียนคุม", "วันที่เอกสารปรับปรุงสินทรัพย์", True, True, True, enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocus(mskDate(CALEN_DOC_NO))
      GoTo BEFORE_EXIT
   End If

   If grdData.rowCount <= 0 Then
      Call GetResMsg(0, "กรุณาระบุข้อมูลรายการครุภัณฑ์ อย่างน้อย 1 รายการ", , vbExclamation)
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
   Dim bNotChange As Boolean

   ValidateDetail = False

   If txtSurveyNo.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขครุภัณฑ์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call CtrlSetFocus(cmdBuilding)
      GoTo BEFORE_EXIT
   End If

   bNotChange = True
   For i = 1 To grdData.rowCount
      If mCArray(i, col.C_RECEIVE_DATE) <> mCArray(i, col.C_RECEIVE_DATE_N) Then
         bNotChange = False
         Exit For
      End If
      If mCArray(i, col.C_USEFUL_LIFE) <> mCArray(i, col.C_USEFUL_LIFE_N) Then
         bNotChange = False
         Exit For
      End If
      If mCArray(i, col.C_PRICE_N) <> mCArray(i, col.C_PRICE) Then
         bNotChange = False
         Exit For
      End If
   Next i

   If bNotChange = True Then
      Call GetResMsg(0, "ไม่สามารถบันทึกได้ เนื่องจาก ไม่มีการเปลี่ยนแปลงข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call CtrlSetFocus(mskDate(CALEN_RECIEVE))
      GoTo BEFORE_EXIT
   End If

   For i = 1 To grdData.rowCount
      If Not AccValidate_Number(mCArray(i, col.C_USEFUL_LIFE_N), "อายุการใช้งาน(ปี)", True) Then
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
   Next i

   For i = 1 To grdData.rowCount
      If dMode = Add Then
         'If mSurveyID = mCArray(i, col.C_ASSET_SURVEY_ID) Then
         '   Call GetResMsg(0, GetMsg(Duplicate_Data, lblSurveyNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         '   mLock.UnlockUI
         '   If cmdBuilding.Enabled And cmdBuilding.Visible Then cmdBuilding.SetFocus
         '   GoTo BEFORE_EXIT
         'End If
      Else
         'If mSurveyID = mCArray(i, col.C_ASSET_SURVEY_ID) And grdData.row <> i Then
         '   Call GetResMsg(0, GetMsg(Duplicate_Data, lblSurveyNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         '   mLock.UnlockUI
         '   If cmdBuilding.Enabled And cmdBuilding.Visible Then cmdBuilding.SetFocus
         '   GoTo BEFORE_EXIT
         'End If
      End If
   Next i

'   If mskDate(CALEN_RECIEVE).Text = gConstMskDate And Len(Trim$(txtUsefulLife_N.Text)) = 0 And Len(Trim$(txtUnitPrice_N.Text)) = 0 Then
'      Call GetResMsg(0, "ไม่สามารถบันทึกได้ เนื่องจาก ไม่มีการเปลี่ยนแปลงข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If mskDate(CALEN_RECIEVE).Enabled And mskDate(CALEN_RECIEVE).Visible Then mskDate(CALEN_RECIEVE).SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If mskDate(CALEN_RECIEVE).Text <> gConstMskDate And mskDate(CALEN_RECIEVE).Text = txtRecieveDate.Text Then
      Call GetResMsg(0, "ไม่สามารถบันทึกได้ เนื่องจาก วันที่ตรวจรับ ไม่เปลี่ยนแปลง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call CtrlSetFocus(mskDate(CALEN_RECIEVE))
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDate(CALEN_RECIEVE).Text, "วันที่ตรวจรับ ", , True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(mskDate(CALEN_RECIEVE))
      GoTo BEFORE_EXIT
   End If
   If txtUsefulLife_N.Text <> "" Then
      If txtUsefulLife_N.Text = txtUsefulLife.Text Then
         Call GetResMsg(0, "ไม่สามารถบันทึกได้ เนื่องจาก อายุการใช้งาน(ปี) ไม่เปลี่ยนแปลง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call CtrlSetFocus(txtUsefulLife_N)
         GoTo BEFORE_EXIT
      End If
      If Not AccValidate_Number(txtUsefulLife_N.Text, "อายุการใช้งาน(ปี)", True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(txtUsefulLife_N)
         GoTo BEFORE_EXIT
      End If
   End If

   If txtUnitPrice_N.Text <> "" Then
      If UnFormat_Number(txtUnitPrice_N.Text) = UnFormat_Number(txtUnitPrice.Text) Then
         Call GetResMsg(0, "ไม่สามารถบันทึกได้ เนื่องจาก ราคาต่อหน่วย ไม่เปลี่ยนแปลง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call CtrlSetFocus(txtUnitPrice_N)
         GoTo BEFORE_EXIT
      End If
'      If Not AccValidate_Number(txtUnitPrice_N.Text, "ราค่าต่อหน่วย", True) Then
'         mLock.UnlockUI
'         Call CtrlSetFocus(txtUnitPrice_N)
'         GoTo BEFORE_EXIT
'      End If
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

Private Sub txtRegDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Len(Trim$(txtRegDocNo.Text)) = 0 Then
   Call GetResMsg(0, GetMsg(Missing_Data, "อ้างอิงเอกสารลงทะเบียนคุม", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
   End If

   If Not A4_GetRegSurveyDoc Then
      Call GetResMsg(0, GetMsg(No_Data_Found, lblRegBuild.Caption), , vbInformation)
      txtRegDocNo.Text = ""
      mLock.UnlockUI
      If txtRegDocNo.Enabled And txtRegDocNo.Visible Then txtRegDocNo.SetFocus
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
   Call gErrhandler.LogError(MODULE_NAME, "txtRegDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLocalMode(dMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case dMode
      Case Initial
'         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
'         cmdDeleteDetail.Enabled = False
         cmdEditDetail.Visible = True
'         cmdDeleteDetail.Visible = True
'         cmdSaveDetail.Enabled = False
'         cmdCancelDetail.Enabled = False
'         cmdSaveDetail.Visible = False
'         cmdCancelDetail.Visible = False
'
         cmdBuilding.Enabled = False
         If grdData.rowCount > 0 Then
            cmdSurveyDetail.Enabled = True
         Else
            cmdSurveyDetail.Enabled = False
         End If
         grdData.Enabled = True
         txtUsefulLife_N.Locked = True
         txtUnitPrice_N.Locked = True
         mskDate(CALEN_RECIEVE).Enabled = False
         cmdCalen(CALEN_RECIEVE).Enabled = False
'         lblStatus.Caption = "สถานะ : "
      Case Ready
'         If mRegDocID <> "" Then
'            cmdAddDetail.Enabled = True
'         Else
'            cmdAddDetail.Enabled = False
'         End If
         If grdData.rowCount > 0 Then
            cmdEditDetail.Enabled = True
'            cmdDeleteDetail.Enabled = True
            If iMode = Edit Then cmdBuilding.Enabled = False
            If iMode = Add Then cmdBuilding.Enabled = True
            cmdSurveyDetail.Enabled = True
            txtUsefulLife_N.Locked = False
            txtUnitPrice_N.Locked = False
            mskDate(CALEN_RECIEVE).Enabled = True
            cmdCalen(CALEN_RECIEVE).Enabled = True
         Else
            cmdEditDetail.Enabled = False
'            cmdDeleteDetail.Enabled = False
            cmdBuilding.Enabled = False
            cmdSurveyDetail.Enabled = False
            txtUsefulLife_N.Locked = True
            txtUnitPrice_N.Locked = True
            mskDate(CALEN_RECIEVE).Enabled = False
            cmdCalen(CALEN_RECIEVE).Enabled = False
         End If
'         cmdSaveDetail.Enabled = True
'         cmdCancelDetail.Enabled = True
         cmdEditDetail.Visible = True
'         cmdDeleteDetail.Visible = True
'         cmdSaveDetail.Visible = False
'         cmdCancelDetail.Visible = False
         grdData.Enabled = True
      Case Add
         cmdBuilding.Enabled = True
'         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
'         cmdDeleteDetail.Enabled = False
'         cmdSaveDetail.Enabled = True
'         cmdCancelDetail.Enabled = True
         cmdEditDetail.Visible = False
'         cmdDeleteDetail.Visible = False
'         cmdSaveDetail.Visible = True
'         cmdCancelDetail.Visible = True
         grdData.Enabled = False
         txtUsefulLife_N.Locked = False
         txtUnitPrice_N.Locked = False
         mskDate(CALEN_RECIEVE).Enabled = True
         cmdCalen(CALEN_RECIEVE).Enabled = True
'         lblStatus.Caption = "สถานะ : จัดทำเอกสารปรับปรุง"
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
   cmdSend.Enabled = cBoolTag(cmdSend.tag)
   If mDocStatus <> A4_DOC_STATUS_O Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdSend.Enabled = False
   End If
   If grdData.rowCount > 0 Then
      cmdSurveyDetail.Enabled = True
   Else
      cmdSurveyDetail.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonAfterGet")
   Err.Raise gErrhandler.LastErrNo, "SetButtonAfterGet", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail()
On Error GoTo ErrHandle
      mSurveyNo = ""
      mSurveyName = ""
      mUsefullife = ""
      mPrice = ""
      mReceiveDate = ""
      mUnitName = ""
      lblStatus.Caption = "สถานะ : "

      txtSurveyNo.Text = mSurveyNo
      txtASurveyNane.Text = mSurveyName
      txtRecieveDate.Text = mReceiveDate
      txtUsefulLife.Text = mUsefullife
      txtUnitPrice.Text = mPrice
      mskDate(CALEN_RECIEVE).Text = gConstMskDate
      txtUsefulLife_N.Text = mUsefullife
      txtUnitPrice_N.Text = mPrice
      cmdSurveyDetail.Enabled = False
      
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
   txtRegDocNo.Text = ""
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
