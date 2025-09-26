VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS407 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11970
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7485
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelToCashier 
      Caption         =   "ยกเลิกส่งการเงิน"
      Height          =   375
      Left            =   5520
      TabIndex        =   70
      Top             =   6735
      Width           =   1425
   End
   Begin VB.CommandButton cmdCancelP126 
      Caption         =   "ยกเลิก พ.1-26"
      Height          =   375
      Left            =   6970
      TabIndex        =   68
      Top             =   6735
      Width           =   1425
   End
   Begin VB.CommandButton cmdUndoCancelP126 
      Caption         =   "Undo ยกเลิก พ.1-26"
      Height          =   375
      Left            =   6970
      TabIndex        =   69
      Top             =   6735
      Width           =   1665
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   30
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   29
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   28
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   27
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   26
      Top             =   6735
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6705
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Height          =   1350
         Left            =   90
         TabIndex        =   4
         Top             =   4820
         Width           =   11505
         Begin EMS.SmartTextBox txtPriceAccs407 
            Height          =   315
            Left            =   1920
            TabIndex        =   34
            Top             =   930
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtBuildNameAccs407 
            Height          =   315
            Left            =   1920
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   570
            Width           =   7425
            _ExtentX        =   13097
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
         Begin EMS.SmartTextBox txtBuildIDAccs407 
            Height          =   315
            Left            =   1920
            TabIndex        =   32
            Top             =   210
            Width           =   1695
            _ExtentX        =   2990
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
         Begin VB.CommandButton cmdAsset 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   3660
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBuildTypeName 
            Height          =   315
            Left            =   5790
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   210
            Width           =   3550
            _ExtentX        =   6271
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
         Begin VB.CommandButton cmdSaveList 
            Caption         =   "บันทึกรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   43
            Top             =   540
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancellist 
            Caption         =   "ยกเลิกรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   44
            Top             =   870
            Width           =   1335
         End
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   7
            Top             =   870
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtPriceMin 
            Height          =   315
            Left            =   5790
            TabIndex        =   60
            Top             =   930
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   6
            Top             =   210
            Width           =   1335
         End
         Begin VB.CommandButton cmdEditlist 
            Caption         =   "แก้ไขรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   46
            Top             =   540
            Width           =   1335
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7770
            TabIndex        =   62
            Top             =   990
            Width           =   285
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคาประเมินขั้นต่ำ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4380
            TabIndex        =   61
            Top             =   990
            Width           =   1305
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคาจำหน่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   915
            TabIndex        =   12
            Top             =   990
            Width           =   915
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1080
            TabIndex        =   11
            Top             =   630
            Width           =   750
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4575
            TabIndex        =   10
            Top             =   270
            Width           =   1110
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3900
            TabIndex        =   9
            Top             =   990
            Width           =   285
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขครุภัณฑ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   630
            TabIndex        =   8
            Top             =   270
            Width           =   1200
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   90
         TabIndex        =   21
         Top             =   6150
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   630
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   120
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3390
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   120
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6330
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   120
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9330
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   120
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   25
            Top             =   180
            Width           =   555
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   24
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   23
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   22
            Top             =   180
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสาร"
         Height          =   2235
         Left            =   90
         TabIndex        =   13
         Top             =   150
         Width           =   11505
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   2
            Left            =   10155
            Style           =   1  'Graphical
            TabIndex        =   65
            Top             =   300
            Width           =   375
         End
         Begin VB.ComboBox cboBidderName 
            Height          =   315
            Left            =   1500
            TabIndex        =   64
            Top             =   1050
            Width           =   5680
         End
         Begin VB.CheckBox chkNotePayType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "แบ่งชำระ"
            Height          =   285
            Left            =   3220
            TabIndex        =   55
            Top             =   1425
            Width           =   945
         End
         Begin EMS.SmartTextBox txtRemarkAccs407 
            Height          =   315
            Left            =   1500
            TabIndex        =   36
            Top             =   1780
            Width           =   9135
            _ExtentX        =   16113
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtDocNoAccs407 
            Height          =   315
            Left            =   1500
            TabIndex        =   35
            Top             =   300
            Width           =   2115
            _ExtentX        =   3731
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
         Begin VB.CommandButton cmdDocno 
            Caption         =   "..."
            Height          =   315
            Left            =   3660
            TabIndex        =   16
            Top             =   300
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   6780
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   300
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   6780
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   680
            Width           =   375
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   0
            Left            =   5610
            TabIndex        =   37
            Top             =   300
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   1
            Left            =   5610
            TabIndex        =   38
            Top             =   675
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtNoticeDocNo 
            Height          =   315
            Left            =   1500
            TabIndex        =   48
            Top             =   675
            Width           =   2115
            _ExtentX        =   3731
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
         Begin EMS.SmartTextBox txtAnnErnAmt 
            Height          =   315
            Left            =   8985
            TabIndex        =   52
            Top             =   680
            Width           =   1635
            _ExtentX        =   2884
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
         Begin EMS.SmartTextBox txtTotalPrice 
            Height          =   315
            Left            =   1500
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   1410
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtNoteErnPercent 
            Height          =   315
            Left            =   4290
            TabIndex        =   56
            Top             =   1410
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   99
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
         Begin EMS.SmartTextBox txtNoteErnAmt 
            Height          =   315
            Left            =   6300
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   1410
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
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
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   2
            Left            =   8985
            TabIndex        =   66
            Top             =   300
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10760
            TabIndex        =   71
            Top             =   735
            Width           =   285
         End
         Begin VB.Label lblDisposalDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จำหน่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8025
            TabIndex        =   67
            Top             =   330
            Width           =   885
         End
         Begin VB.Label lblPayStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "การชำระเงิน :"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   9660
            TabIndex        =   59
            Top             =   1110
            Width           =   975
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "%  เป็นจำนวนเงิน"
            Height          =   195
            Left            =   4890
            TabIndex        =   57
            Top             =   1470
            Width           =   1275
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคารวม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   795
            TabIndex        =   54
            Top             =   1470
            Width           =   630
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินหลักประกัน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7350
            TabIndex        =   51
            Top             =   735
            Width           =   1560
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ประมูลได้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   50
            Top             =   1110
            Width           =   960
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ประกาศ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   49
            Top             =   735
            Width           =   930
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-26"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   555
            TabIndex        =   20
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26 "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4695
            TabIndex        =   19
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblNoticeDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5055
            TabIndex        =   18
            Top             =   735
            Width           =   480
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   750
            TabIndex        =   17
            Top             =   1840
            Width           =   675
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2415
         Left            =   90
         TabIndex        =   31
         Top             =   2400
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   4260
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS407.frx":0000
         FormatStyle(2)  =   "frmACCS407.frx":015C
         FormatStyle(3)  =   "frmACCS407.frx":020C
         FormatStyle(4)  =   "frmACCS407.frx":02C0
         FormatStyle(5)  =   "frmACCS407.frx":0398
         FormatStyle(6)  =   "frmACCS407.frx":0450
         FormatStyle(7)  =   "frmACCS407.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS407.frx":0550
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   2
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   1
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   0
      Top             =   6735
      Width           =   1425
   End
   Begin VB.CommandButton cmdCancelApprove 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   45
      Top             =   6735
      Width           =   1425
   End
   Begin VB.CommandButton cmdToCashier 
      Caption         =   "ส่งการเงิน"
      Height          =   375
      Left            =   5520
      TabIndex        =   63
      Top             =   6735
      Width           =   1425
   End
End
Attribute VB_Name = "frmACCS407"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS407"
Private Const SCREEN_ID As String = "ACCS407"
Private Const TITLE_NAME As String = " ตัดทะเบียนคุมสินทรัพย์กลุ่มอาคารสถานที่"
Private CountAct As Long

Private iMode As Enum_ScrMode
Private iModeList As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mDoc_id As String
Private mDoc_no As String
Private mBuild_No As String
Private mBuild_Name As String
Private mOffTypeData() As BuildingType
Private lookup As Integer
Private mDuplicateField As String
Private mConfirm As String
Private mPayStatus As String
Private mAnnErnStatus As String
Private mCanCancelP126 As String

Private mCreditorData() As CreditorType

Private Enum COL
   SEQ
   BUILD_NO
   BUILD_NAME
   PRICE
   PRICE_MIN
   BUILD_ID
   BUILD_TYPE_ID
   BUILD_TYPE_NAME
   count
End Enum

Private Enum GCOL
   BUILD_NO
   BUILD_NAME
   RECEIVE_DATE
   PRICE
   BUILD_ID
   BUILD_TYPE_NAME
   C_COUNT
End Enum

'GRID1
Private Const CONST_COL_COUNT = 3
Private Const CONST_1 = 0
Private Const CONST_2 = 1
Private Const CONST_3 = 2

Private out_1 As String
Private out_2 As String
Private out_3 As String

Private lng_1 As Long
Private lng_2 As Long
Private lng_3 As Long

Dim blnEOF As Boolean

'GRID2
Private Const CONST_COL_COUNT2 = 2
Private Const CONST_DETAIL = 0
Private Const CONST_AMOUNT = 1
Private out_DETAIL As String
Private out_AMOUNT As String
Private lng_DETAIL As Long
Private lng_AMOUNT As Long
Private mCGridEX2 As CGridEX
Private mCArray2 As CgrdArray
Dim blnEOF2 As Boolean

Private Sub chkNotePayType_Click()
On Error GoTo ErrHandle

   If chkNotePayType.value = CHK_TRUE Then
      txtNoteErnPercent.Enabled = True
   Else
      txtNoteErnPercent.Text = ""
      txtNoteErnAmt.Text = ""
      txtNoteErnPercent.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkNotePayType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   iMode = Add
   iModeList = Ready
   Call ClearAll
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   

   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   Call setHeader(True)

   txtDocNoAccs407.SetFocus
   chkNotePayType.value = CHK_FALSE
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle

   iModeList = Add
   
   Call ClearField

   Call SetListMode(iModeList)
   Call setControl(True)
   
   txtBuildIDAccs407.SetFocus
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(Mskdate(Index))
   
   mLock.UnlockUI
   If Mskdate(Index).Enabled Then
      Mskdate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelApprove_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   sRow = grdData.row
   
   txtDocNoAccs407.Text = mDoc_no
   
   Dim sDetail As String
   sDetail = " ต้องการยกเลิกยืนยันเอกสารตัดทะเบียนคุมสินทรัพย์หรือไม่"
   
   If MsgBox(sDetail, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not CancelDoc Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   iModeList = Initial
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelList_Click()
On Error GoTo ErrHandle

   If grdData.rowCount > 0 Then
      Call FocusGrid
      cmdDeleteList.Enabled = True
      If grdData.Enabled Then grdData.SetFocus
   Else
      Call ClearField
      Call setControl(False)
      cmdDeleteList.Enabled = False
      If cmdAddList.Enabled Then cmdAddList.SetFocus
   End If
   
   iModeList = Ready
   Call SetListMode(iModeList)

   



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAsset_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS407_1
   
   Set frm = New frmACCS407_1
   frm.show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtBuildNameAccs407.Text = frm.P_BUILD_NAME
   txtBuildIDAccs407.tag = frm.P_BUILD_ID
   txtBuildIDAccs407.Text = frm.P_BUILD_NO
   txtBuildTypeName.Text = frm.P_BUILD_TYPE_NAME
   
   
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAsset_Click")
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
   
   Dim sRow As String
   sRow = grdData.row
   txtDocNoAccs407.Text = mDoc_no
   Dim sDetail As String
   sDetail = "ยืนยันตัดทะเบียนคุมสินทรัพย์ กลุ่มอาคารสถานที่"
   
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not ConfirmDoc Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   iModeList = Initial
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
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

Private Sub cmdCancelP126_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long
   
    If MsgBox(GetMsg(Confirmation, "ยกเลิก พ.1-26 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CancelCutAsset("Y") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then GoTo BEFORE_EXIT

   iMode = Ready
   iModeList = Initial

   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelP126_Click")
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
   
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = "เอกสารตัดทะเบียนคุมสินทรัพย์ กลุ่มอาคารสถานที่"
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearAll
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   
   iMode = Initial
   iModeList = Initial
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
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

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle

   Dim sDetail As String
   sDetail = "รายการสินทรัพย์ กลุ่มอาคารสถานที่"
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   
   mCArray.Remove (grdData.row)
   mCGridEX.Rebind
   
   If grdData.rowCount > 0 Then
      Call FocusGrid
      cmdDeleteList.Enabled = True
   Else
      Call ClearField
      cmdDeleteList.Enabled = False
      iModeList = Ready
      Call SetListMode(iModeList)
      Call setControl(False)
   End If
   Calsum
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS407s
   Set frm = New frmACCS407s
   
   frm.show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   mDoc_id = frm.P_DOC_ID
   mDoc_no = frm.P_DOC_NO
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
'   txtDocNoAccs407.Text = frm.P_DOC_NO
'   txtDocNoAccs407.tag = frm.P_DOC_ID
'   txtRemarkAccs407.Text = frm.P_REMARK
'   Mskdate(0).Text = frm.P_DOC_DATE
'   Mskdate(1).Text = frm.P_DISPOSAL_DATE
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocno_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = Edit
   iModeList = Ready
      
   Call setHeader(True)
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   Call FocusGrid
   Call setControl(True)

  
   If grdData.Enabled Then grdData.SetFocus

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateHead Then
      GoTo BEFORE_EXIT
   End If
   
'   If iMode = Add Or iMode = Edit Then
'      If grdData.Rowcount = 0 Then
'      Call MsgBox("กรุณาระบุข้อมูลรายการรายละเอียดครุภัณฑ์อย่างน้อย 1 รายการ", vbOKOnly, "ข้อความเตือน")
'      GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not SaveData Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      If mDuplicateField = "DOC_NO" Then
         If txtDocNoAccs407.Enabled And txtDocNoAccs407.Visible Then txtDocNoAccs407.SetFocus
      ElseIf mDuplicateField = "BUILD_ID" Then
         If grdData.Enabled Then grdData.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   mDoc_no = Trim$(txtDocNoAccs407.Text)


   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   iMode = Ready
   iModeList = Initial
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   mDoc_no = Trim$(txtDocNoAccs407.Text)
    
    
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

Private Sub cmdSaveList_Click()
On Error GoTo ErrHandle

   Dim pData(COL.count) As String
   Dim str As String
   Dim tmpseq As Double
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
         
   tmpseq = grdData.rowCount + 1

   pData(COL.SEQ) = tmpseq
   pData(COL.BUILD_ID) = txtBuildIDAccs407.tag
   pData(COL.BUILD_NO) = txtBuildIDAccs407.Text
   pData(COL.BUILD_NAME) = txtBuildNameAccs407.Text
   pData(COL.PRICE) = txtPriceAccs407.Text
   pData(COL.PRICE_MIN) = txtPriceMin.Text
   pData(COL.BUILD_TYPE_NAME) = txtBuildTypeName.Text
        

   
   str = txtBuildIDAccs407.Text

   mCArray.Add pData
   mCGridEX.Rebind
   
   Calsum
   
   grdData.row = mCArray.FindPattern(COL.BUILD_NO, str)
   
   If iModeList = Add Then Call setControl(True)

   Call ClearField
   
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveList_Click")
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

   Dim frm As frmACCS407s
   
   Set frm = New frmACCS407s
   frm.show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   mDoc_id = frm.P_DOC_ID
   mDoc_no = frm.P_DOC_NO
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
'   txtDocNoAccs407.Text = frm.P_DOC_NO
'   txtDocNoAccs407.tag = frm.P_DOC_ID
'   txtRemarkAccs407.Text = frm.P_REMARK
'   Mskdate(0).Text = frm.P_DOC_DATE
'   Mskdate(1).Text = frm.P_DISPOSAL_DATE

   
   iMode = Ready
   Call SetLocalMode(iMode)
   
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


Private Function SendToCashier(ByVal pSendFlag As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   SendToCashier = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CUT_ASSET_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "B") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", pSendFlag) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A4_UpdCutAssetSendCashier", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, rcode) Then GoTo BEFORE_EXIT

   SendToCashier = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SendToCashier")
   Err.Raise gErrhandler.LastErrNo, "ConfirmDoc", gErrhandler.LastErrMsg
End Function

Private Sub cmdToCashier_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim sRow As String
   sRow = grdData.row

   txtDocNoAccs407.Text = mDoc_no
   
   If MsgBox(GetMsg(Confirmation, " ยืนยัน ส่งการเงิน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT

   If Not SendToCashier("S") Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT

   iMode = Ready
   iModeList = Initial

   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToCashier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelToCashier_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim sRow As String
   sRow = grdData.row

   txtDocNoAccs407.Text = mDoc_no

   If MsgBox(GetMsg(Confirmation, " ยืนยัน ยกเลิกส่งการเงิน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT

   If Not SendToCashier("C") Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT

   iMode = Ready
   iModeList = Initial

   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelToCashier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUndoCancelP126_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long
   
   If MsgBox(GetMsg(Confirmation, "Undo ยกเลิก พ.1-26 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CancelCutAsset("N") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then GoTo BEFORE_EXIT

   iMode = Ready
   iModeList = Initial

   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUndoCancelP126_Click")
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
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(2).Picture = LoadResPicture("CALENDAR", 0)
   iMode = Initial
   iModeList = Initial
   lookup = 0
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocno.tag = "SEARCH"
'   txtDocNoAccs407.tag = "SEARCH"
   cmdApprove.tag = "APPROVE"
   cmdCancelApprove.tag = "CANCEL"
   cmdToCashier.tag = "SEND"
   cmdCancelToCashier.tag = "CANCEL_SEND"
   cmdCancelP126.tag = "CANCEL_P126"
   cmdUndoCancelP126.tag = "UNDO_CANCEL_P126"
   mCanCancelP126 = ""
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SetTabIndex
   'Call LoadCboData
   Call setHeader(False)
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   Call SetMode(Me, iMode)
   
   'Call LoadCboSelectCreditorName(cboBidderName, mCreditorData, gUser.ORG_ID, True, True)
   Call LoadCboCreditorName(cboBidderName, mCreditorData, gUser.ORG_ID, False, True)

   chkNotePayType.value = False
   
   txtBuildTypeName.Enabled = False
   txtBuildIDAccs407.Enabled = False
   txtBuildNameAccs407.Enabled = False
   txtPriceAccs407.Enabled = False
   txtPriceMin.Enabled = False
   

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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจำหน่าย", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมิน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "build_id", 0, jgexAlignRight)
   
   m_TotalWidth = 24
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
      

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mDoc_no) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_GetCutAssetBuildDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT_N"))

   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   
   mConfirm = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   txtTotalPrice.Text = Format_Number(SASDGetValue(gSaSc, rcode, "TOTAL_PRICE"))
   txtDocNoAccs407.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   mCanCancelP126 = SASDGetValue(gSaSc, rcode, "CAN_CANCEL_P126")
   
   If lookup = 1 Then
      txtDocNoAccs407.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
      txtDocNoAccs407.tag = SASDGetValue(gSaSc, rcode, "CUT_BUILD_DOC_ID")
      mDoc_id = txtDocNoAccs407.tag
      mDoc_no = Trim$(txtDocNoAccs407.Text)
      lookup = 0
   End If
   
   txtRemarkAccs407.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   Mskdate(0).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   Mskdate(2).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE"))
   txtNoticeDocNo.Text = SASDGetValue(gSaSc, rcode, "NOTICE_DOC_NO")
   If SASDGetValue(gSaSc, rcode, "NOTICE_DOC_DATE") <> "" Then Mskdate(1).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "NOTICE_DOC_DATE"))
   cboBidderName.Text = SASDGetValue(gSaSc, rcode, "BIDDER_NAME")
   txtAnnErnAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "ANN_ERN_AMT"))
   
   If SASDGetValue(gSaSc, rcode, "NOTE_PAY_TYPE") = "P" Then
      chkNotePayType.value = CHK_TRUE
      txtNoteErnPercent.Text = SASDGetValue(gSaSc, rcode, "NOTE_ERN_PERCENT")
      txtNoteErnAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "NOTE_ERN_AMT"))
   Else
      chkNotePayType.value = CHK_FALSE
      txtNoteErnPercent.Text = ""
      txtNoteErnAmt.Text = ""
   End If
   mPayStatus = SASDGetValue(gSaSc, rcode, "PAY_STATUS")
   mAnnErnStatus = SASDGetValue(gSaSc, rcode, "ANN_ERN_STATUS")
   If mConfirm = "C" Then
        lblPayStatus.Caption = "สถานะ : ยืนยันข้อมูลแล้ว"
   ElseIf mConfirm = "X" Then
        lblPayStatus.Caption = "สถานะ : ยกเลิกผลการขายทอดตลาด"
   ElseIf mPayStatus = "N" And mAnnErnStatus = "N" Then
      lblPayStatus.Caption = "การชำระเงิน : ยังไม่ชำระเงิน"
   ElseIf mPayStatus = "S" And mAnnErnStatus = "S" Then
      lblPayStatus.Caption = "การชำระเงิน : ส่งชำระเงิน"
   ElseIf mPayStatus = "S" And mAnnErnStatus = "C" Then
      lblPayStatus.Caption = "การชำระเงิน : ส่งชำระเงิน (ชำระเงินหลักประกันฯ แล้ว)"
   ElseIf mPayStatus = "P" Then
      lblPayStatus.Caption = "การชำระเงิน : ชำระเงินแล้วบางส่วน"
   ElseIf mPayStatus = "C" Then
      lblPayStatus.Caption = "การชำระเงิน : ชำระเงินครบแล้ว"
   End If
   
   Set cls = New clsPipeData

   If Not cls.init(gSaSc, ColumnPipe, rowCount, COL.count, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL.BUILD_ID, "BUILD_ID")
   Call cls.SetValue(COL.BUILD_NAME, "BUILD_NAME")
   Call cls.SetValue(COL.BUILD_NO, "BUILD_NO")
   Call cls.SetValue(COL.BUILD_TYPE_ID, "BUILD_TYPE_ID")
   Call cls.SetValue(COL.BUILD_TYPE_NAME, "BUILD_TYPE_NAME")
   Call cls.SetValue(COL.PRICE, "PRICE")
   Call cls.SetValue(COL.PRICE_MIN, "PRICE_MIN")

   For i = 0 To rowCount - 1
      pData(COL.SEQ) = i + 1
      pData(COL.BUILD_ID) = cls.GetValue(COL.BUILD_ID)
      pData(COL.BUILD_NAME) = cls.GetValue(COL.BUILD_NAME)
      pData(COL.BUILD_NO) = cls.GetValue(COL.BUILD_NO)
      pData(COL.BUILD_TYPE_ID) = cls.GetValue(COL.BUILD_TYPE_ID)
      pData(COL.BUILD_TYPE_NAME) = cls.GetValue(COL.BUILD_TYPE_NAME)
      pData(COL.PRICE) = Format_Number(cls.GetValue(COL.PRICE))
      pData(COL.PRICE_MIN) = Format_Number(cls.GetValue(COL.PRICE_MIN))
      mCArray.Add pData
   Next i
   
   
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS407 = Nothing
   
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

   Call FocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
   Dim i As Integer
   Dim obj As control
   
   txtBuildIDAccs407.Text = ""
   txtBuildNameAccs407.Text = ""
   txtPriceAccs407.Text = ""
   txtBuildTypeName.Text = ""
   txtPriceMin.Text = ""
   
   'cboType.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   '---------------- COMMAND ---------------
   Select Case Mode
      Case Initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag) 'True
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag) 'True
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False

         cmdApprove.Visible = False
         cmdApprove.Enabled = False
         cmdCancelApprove.Visible = False
         cmdCancelApprove.Enabled = False
         cmdToCashier.Visible = False
         cmdToCashier.Enabled = False
         cmdCancelToCashier.Visible = False
         cmdCancelToCashier.Enabled = False
         
         cmdCancelP126.Visible = False
         cmdCancelP126.Enabled = False
         cmdUndoCancelP126.Visible = False
         cmdUndoCancelP126.Enabled = False
         mCanCancelP126 = ""
         
      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = False
         cmdSearch.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
         cmdApprove.Visible = False
         cmdApprove.Enabled = False
         cmdCancelApprove.Visible = False
         cmdCancelApprove.Enabled = False
         cmdToCashier.Visible = False
         cmdToCashier.Enabled = False
         cmdCancelToCashier.Visible = False
         cmdCancelToCashier.Enabled = False
         
         cmdCancelP126.Visible = False
         cmdCancelP126.Enabled = False
         cmdUndoCancelP126.Visible = False
         cmdUndoCancelP126.Enabled = False
         mCanCancelP126 = ""
      
      Case Edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = False
         cmdSearch.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
         cmdApprove.Visible = False
         cmdApprove.Enabled = False
         cmdCancelApprove.Visible = False
         cmdCancelApprove.Enabled = False
         cmdToCashier.Visible = False
         cmdToCashier.Enabled = False
         cmdCancelToCashier.Visible = False
         cmdCancelToCashier.Enabled = False
         
         cmdCancelP126.Visible = False
         cmdCancelP126.Enabled = False
         cmdUndoCancelP126.Visible = False
         cmdUndoCancelP126.Enabled = False
      
      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag) 'True
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag) 'True
         cmdDelete.Visible = True
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag) 'True
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag) 'True
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         
         cmdApprove.Visible = False
         cmdApprove.Enabled = False
         cmdCancelApprove.Visible = False
         cmdCancelApprove.Enabled = False
         cmdToCashier.Visible = False
         cmdToCashier.Enabled = False
         cmdCancelToCashier.Visible = False
         cmdCancelToCashier.Enabled = False
         cmdCancelP126.Visible = False
         cmdCancelP126.Enabled = False
         cmdUndoCancelP126.Visible = False
         cmdUndoCancelP126.Enabled = False
         
         If mConfirm = "C" Then
            cmdDelete.Enabled = False
            cmdEdit.Enabled = False
            
            cmdApprove.Visible = False
            cmdApprove.Enabled = False
            cmdCancelApprove.Visible = True
            cmdCancelApprove.Enabled = cBoolTag(cmdCancelApprove.tag)
            
            cmdToCashier.Visible = False
            cmdToCashier.Enabled = False
            cmdCancelToCashier.Visible = False
            cmdCancelToCashier.Enabled = False
            
            cmdCancelP126.Visible = False
            cmdCancelP126.Enabled = False
            cmdUndoCancelP126.Visible = False
            cmdUndoCancelP126.Enabled = False
         End If

         If mConfirm = "X" Then
            cmdDelete.Enabled = False
            cmdEdit.Enabled = False
            
            cmdApprove.Visible = False
            cmdApprove.Enabled = False
            cmdCancelApprove.Visible = False
            cmdCancelApprove.Enabled = False
            
            cmdToCashier.Visible = False
            cmdToCashier.Enabled = False
            cmdCancelToCashier.Visible = False
            cmdCancelToCashier.Enabled = False
            
            cmdCancelP126.Visible = False
            cmdCancelP126.Enabled = False
            cmdUndoCancelP126.Visible = True
            cmdUndoCancelP126.Enabled = cBoolTag(cmdUndoCancelP126.tag)
         End If

         If mConfirm = "O" Then
            cmdUndoCancelP126.Visible = False
            cmdUndoCancelP126.Enabled = False
            
            If mPayStatus = "N" And mAnnErnStatus = "N" Then
               cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               
               cmdApprove.Visible = False
               cmdApprove.Enabled = False
               cmdCancelApprove.Visible = False
               cmdCancelApprove.Enabled = False
               
               cmdToCashier.Visible = True
               cmdToCashier.Enabled = cBoolTag(cmdToCashier.tag)
               cmdCancelToCashier.Visible = False
               cmdCancelToCashier.Enabled = False
               
               If mCanCancelP126 = "Y" Then
                    cmdCancelP126.Visible = True
                    cmdCancelP126.Enabled = cBoolTag(cmdCancelP126.tag)
               Else
                    cmdCancelP126.Visible = False
                    cmdCancelP126.Enabled = False
               End If
               
            ElseIf mPayStatus = "S" And mAnnErnStatus = "S" Then
               cmdDelete.Enabled = False 'cBoolTag(cmdDelete.tag)
               cmdEdit.Enabled = False 'cBoolTag(cmdEdit.tag)
               
               cmdApprove.Visible = False
               cmdApprove.Enabled = False
               cmdCancelApprove.Visible = False
               cmdCancelApprove.Enabled = False
               
               cmdToCashier.Visible = False
               cmdToCashier.Enabled = False
               cmdCancelToCashier.Visible = True
               cmdCancelToCashier.Enabled = cBoolTag(cmdCancelToCashier.tag)
               
               cmdCancelP126.Visible = False
               cmdCancelP126.Enabled = False
               
            Else
               cmdDelete.Enabled = False
               cmdEdit.Enabled = False
               
               cmdCancelApprove.Enabled = False
               cmdCancelApprove.Visible = False
               cmdToCashier.Visible = False
               cmdToCashier.Enabled = False
               cmdCancelToCashier.Visible = False
               cmdCancelToCashier.Enabled = False
               cmdCancelP126.Visible = False
               cmdCancelP126.Enabled = False
               
               If mPayStatus = "C" And mAnnErnStatus = "C" Then
                  cmdApprove.Visible = True
                  cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
               Else
                  cmdApprove.Visible = True
                  cmdApprove.Enabled = False
               End If
            End If
         End If
   End Select
   
' ---------------- CONTROL ---------------
   Select Case Mode
      Case Initial
         Call setControl(False)
         Call setHeader(False)
            txtDocNoAccs407.Enabled = True
            cmdDocno.Enabled = cBoolTag(cmdSearch.tag)
            
      Case Add
         Call setControl(False)
         Call setHeader(True)
         txtDocNoAccs407.Enabled = True
         cmdDocno.Enabled = False

      Case Edit
         Call setControl(False)
         Call setHeader(True)
         txtDocNoAccs407.Enabled = True
         cmdDocno.Enabled = False

      Case Ready
         Call setControl(False)
         Call setHeader(False)
         txtDocNoAccs407.Enabled = True
         cmdDocno.Enabled = cBoolTag(cmdSearch.tag)
   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub setControl(pFlag As Boolean)
On Error GoTo ErrHandle
 
   cmdAsset.Enabled = pFlag
   txtBuildIDAccs407.Enabled = pFlag
   txtPriceAccs407.Enabled = pFlag
   txtPriceMin.Enabled = pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setControl")
   Err.Raise gErrhandler.LastErrNo, "setControl", gErrhandler.LastErrMsg
End Sub

Private Sub setHeader(pFlag As Boolean)
On Error GoTo ErrHandle

   Mskdate(0).Enabled = pFlag
   cmdCalen(0).Enabled = pFlag
   Mskdate(1).Enabled = pFlag
   cmdCalen(1).Enabled = pFlag
   Mskdate(2).Enabled = pFlag
   cmdCalen(2).Enabled = pFlag
   txtNoticeDocNo.Enabled = pFlag
   cboBidderName.Enabled = pFlag
   txtAnnErnAmt.Enabled = pFlag
   chkNotePayType.Enabled = pFlag
   txtNoteErnPercent.Enabled = pFlag And (chkNotePayType.value = CHK_TRUE)
   txtRemarkAccs407.Enabled = pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setHeader")
   Err.Raise gErrhandler.LastErrNo, "setHeader", gErrhandler.LastErrMsg
End Sub


Private Sub SetListMode(Mode As Enum_ScrMode)

   Select Case Mode
      Case Initial
         cmdAddList.Visible = False
         cmdAddList.Enabled = False
         cmdDeleteList.Visible = False
         cmdDeleteList.Enabled = False
         cmdEditlist.Visible = False
         cmdEditlist.Enabled = False
         cmdSaveList.Visible = False
         cmdSaveList.Enabled = False
         cmdCancellist.Visible = False
         cmdCancellist.Enabled = False
         grdData.Enabled = True

      Case Add
         cmdAddList.Visible = True
         cmdAddList.Enabled = False
         cmdDeleteList.Visible = False
         cmdDeleteList.Enabled = False
         cmdEditlist.Visible = False
         cmdEditlist.Enabled = False
         cmdSaveList.Visible = True
         cmdSaveList.Enabled = True
         cmdCancellist.Visible = True
         cmdCancellist.Enabled = True
         grdData.Enabled = False
 



      Case Ready
         cmdAddList.Visible = True
         cmdAddList.Enabled = True
         If grdData.rowCount > 0 Then
            cmdDeleteList.Visible = True
            cmdDeleteList.Enabled = True
            cmdEditlist.Visible = True
            cmdEditlist.Enabled = True
   
        Else
            cmdDeleteList.Visible = False
            cmdDeleteList.Enabled = False
            cmdEditlist.Visible = False
            cmdEditlist.Enabled = False

         End If
         cmdSaveList.Visible = False
         cmdSaveList.Enabled = False
         cmdCancellist.Visible = False
         cmdCancellist.Enabled = False
         grdData.Enabled = True

   End Select

End Sub

Private Sub FocusGrid()
On Error GoTo ErrHandle
Dim row As Long
   
   row = grdData.row

   If row <= 0 Then
'      cmdDelete.enabled = False
'      cmdEdit.enabled = False
      GoTo BEFORE_EXIT
'   Else
'      cmdDelete.enabled = cBoolTag(cmdDelete.tag)
'      cmdEdit.enabled = cBoolTag(cmdEdit.tag)
   End If
   
   
      txtBuildIDAccs407.tag = mCArray(row, COL.BUILD_ID)
      txtBuildIDAccs407.Text = mCArray(row, COL.BUILD_NO)
      txtBuildNameAccs407.Text = mCArray(row, COL.BUILD_NAME)
      txtPriceAccs407.Text = mCArray(row, COL.PRICE)
      txtBuildTypeName.Text = mCArray(row, COL.BUILD_TYPE_NAME)
      txtPriceMin.Text = mCArray(row, COL.PRICE_MIN)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      Call ClearAll
      If grdData.rowCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      iMode = Initial
      iModeList = Initial
   ElseIf iMode = Edit Then
      lookup = 1
      If Not LoadData Then
         iMode = Initial
         iModeList = Initial
      Else
         iMode = Ready
         iModeList = Initial
      End If
   End If
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

   
   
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

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim i As Long

   Dim sDOC_NO As String
   Dim sDOC_DATE As String
   Dim sROW_COUNT As String
   Dim sDISPOSAL_DATE As String
   Dim sRemark As String
   Dim sTotalPrice As String
   Dim sPrice As String

   Dim sNoticeDocNo As String
   Dim sNoticeDocDate As String
   Dim sAnnErnAmt As String
   Dim sBidderName As String
   Dim sNotePayType As String
   Dim sNoteErnPercent As String
   Dim sNoteErnAmt As String


   SaveData = False

   sDOC_NO = Trim$(txtDocNoAccs407.Text)
   sDOC_DATE = Trim$(Mskdate(0).Text)
   sDISPOSAL_DATE = Trim$(Mskdate(2).Text)
   sRemark = Trim$(txtRemarkAccs407.Text)
   sROW_COUNT = mCArray.ItemCount
   sTotalPrice = Trim$(txtTotalPrice.Text)

   sNoticeDocNo = Trim$(txtNoticeDocNo.Text)
   sNoticeDocDate = DateDMY2YMD(Mskdate(1).Text)
   sAnnErnAmt = UnFormat_Number(txtAnnErnAmt.Text)
   sBidderName = cboBidderName.Text
   If chkNotePayType.value = CHK_TRUE Then
      sNotePayType = "P"
      sNoteErnPercent = txtNoteErnPercent.Text
      sNoteErnAmt = UnFormat_Number(txtNoteErnAmt.Text)
   Else
      sNotePayType = "C"
      sNoteErnPercent = ""
      sNoteErnAmt = "0"
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", DateDMY2YMD(sDOC_DATE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE", DateDMY2YMD(sDISPOSAL_DATE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_CNT_N", sROW_COUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_PRICE", CDbl(UnFormat_Number(sTotalPrice))) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "NOTICE_DOC_NO", sNoticeDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTICE_DOC_DATE", sNoticeDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ANN_ERN_AMT", sAnnErnAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BIDDER_NAME", sBidderName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_PAY_TYPE", sNotePayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_ERN_PERCENT", sNoteErnPercent) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_ERN_AMT", sNoteErnAmt) Then GoTo BEFORE_EXIT


   For i = 0 To sROW_COUNT - 1
     If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_ID", mCArray(i + 1, COL.BUILD_ID), i) Then GoTo BEFORE_EXIT
     If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE", UnFormat_Number(mCArray(i + 1, COL.PRICE)), i) Then GoTo BEFORE_EXIT
     If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE_MIN", UnFormat_Number(mCArray(i + 1, COL.PRICE_MIN)), i) Then GoTo BEFORE_EXIT
   Next i

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A4_InsCutAssetBuildDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then
         mDuplicateField = SASDGetValue(gSaSc, rcode, "FIELD")
         GoTo BEFORE_EXIT
      End If
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      mDoc_no = sDOC_NO
      mDoc_id = SASDGetValue(gSaSc, rcode, "CUT_BUILD_DOC_ID")
      mConfirm = "O"
      
   Else: iMode = Edit
      If Not SASDAddVar(gSaSc, pSASD, "CUT_BUILD_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A4_UpdCutAssetBuildDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then
         mDuplicateField = SASDGetValue(gSaSc, rcode, "FIELD")
         GoTo BEFORE_EXIT
      End If
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sBUDGET_YEAR As String

   DeleteData = False
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CUT_BUILD_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A4_DelCutAssetBuildDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim i As Long
            If txtBuildIDAccs407.Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขครุภัณฑ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtBuildIDAccs407.Enabled Then txtBuildIDAccs407.SetFocus
               GoTo BEFORE_EXIT
            End If

            If txtBuildNameAccs407.Text = "" Then
                  If Len(Trim$(txtBuildIDAccs407.Text)) = 0 Then
                     Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขครุภัณฑ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     If txtBuildIDAccs407.Enabled Then txtBuildIDAccs407.SetFocus
                     GoTo BEFORE_EXIT
                  End If
                  
                  If Not LoadBuild Then
                     If txtBuildIDAccs407.Enabled Then txtBuildIDAccs407.SetFocus
                     GoTo BEFORE_EXIT
                  End If
            End If

            If Not AccValidate_Number(txtPriceAccs407.Text, "ราคาจำหน่าย", True) Then
               mLock.UnlockUI
               If txtPriceAccs407.Enabled Then txtPriceAccs407.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_Number(txtPriceMin.Text, "ราคาประเมิน", True) Then
               mLock.UnlockUI
               If txtPriceMin.Enabled Then txtPriceMin.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If CDbl(UnFormat_Number(txtPriceAccs407.Text)) < CDbl(UnFormat_Number(txtPriceMin.Text)) Then
               Call GetResMsg(0, "ราคาจำหน่ายห้ามต่ำกว่าราคาประเมิน", "ราคาจำหน่ายห้ามต่ำกว่าราคาประเมิน", vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtPriceMin.Enabled Then txtPriceMin.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If iModeList = Add Then
                i = 0
               ElseIf iModeList = Initial Or iModeList = Ready Then
                i = grdData.row
            End If
            
            If Not ChkDupGridData(mCArray, txtBuildIDAccs407.Text, i, COL.BUILD_NO, "หมายเลขครุภัณฑ์") Then
               mLock.UnlockUI
               If txtBuildIDAccs407.Enabled Then txtBuildIDAccs407.SetFocus
               GoTo BEFORE_EXIT
            End If


   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtDocNoAccs407.tabIndex = Index
   Index = Index + 1
   cmdDocno.tabIndex = Index
   Index = Index + 1
   Mskdate(0).tabIndex = Index
   Index = Index + 1
   cmdCalen(0).tabIndex = Index
   Index = Index + 1
   Mskdate(2).tabIndex = Index
   Index = Index + 1
   cmdCalen(2).tabIndex = Index
   Index = Index + 1
   txtNoticeDocNo.tabIndex = Index
   Index = Index + 1
   Mskdate(1).tabIndex = Index
   Index = Index + 1
   cmdCalen(1).tabIndex = Index
   Index = Index + 1
   txtAnnErnAmt.tabIndex = Index
   Index = Index + 1
   cboBidderName.tabIndex = Index
   Index = Index + 1
   chkNotePayType.tabIndex = Index
   Index = Index + 1
   txtNoteErnPercent.tabIndex = Index
   Index = Index + 1
   txtRemarkAccs407.tabIndex = Index
   Index = Index + 1
   
   txtBuildIDAccs407.tabIndex = Index
   Index = Index + 1
   cmdAsset.tabIndex = Index
   Index = Index + 1
   txtBuildTypeName.tabIndex = Index
   Index = Index + 1
   txtBuildNameAccs407.tabIndex = Index
   Index = Index + 1
   txtPriceAccs407.tabIndex = Index
   Index = Index + 1
   txtPriceMin.tabIndex = Index
   Index = Index + 1
   
   cmdAddList.tabIndex = Index
   Index = Index + 1
   cmdDeleteList.tabIndex = Index
   Index = Index + 1
   cmdSaveList.tabIndex = Index
   Index = Index + 1
   cmdCancellist.tabIndex = Index
   Index = Index + 1


   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdApprove.tabIndex = Index
   Index = Index + 1
   cmdCancelApprove.tabIndex = Index
   Index = Index + 1
   cmdToCashier.tabIndex = Index
   Index = Index + 1
   cmdCancelToCashier.tabIndex = Index
   Index = Index + 1
   cmdCancelP126.tabIndex = Index
   Index = Index + 1
   cmdUndoCancelP126.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAll(Optional pClearDocNo As Boolean = True)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name = "txtDocNoAccs407" Then
            If pClearDocNo Then
               obj.Text = ""
            End If
         Else
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = 1
      ElseIf TypeOf obj Is MaskEdBox Then
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
      End If
   Next obj
   Mskdate(0).Text = gConstMskDate
   Mskdate(1).Text = gConstMskDate
   lblPayStatus.Caption = "การชำระเงิน : "
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearAll", gErrhandler.LastErrMsg
End Sub

Private Function ValidateHead() As Boolean
On Error GoTo ErrHandle
Dim enErrType As Enum_ErrorType
   ValidateHead = False
   
   Dim i As Long


   If txtDocNoAccs407.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ พ.1-26", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNoAccs407.Enabled Then txtDocNoAccs407.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(Mskdate(0).Text, lblDocDate.Caption, True, True) Then
      mLock.UnlockUI
      If Mskdate(0).Visible And Mskdate(0).Enabled Then
         Mskdate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(Mskdate(2).Text, lblDisposalDate.Caption, True, True) Then
      mLock.UnlockUI
      If Mskdate(2).Visible And Mskdate(2).Enabled Then
         Mskdate(2).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_Compare(Mskdate(2).Text, Mskdate(0).Text, lblDisposalDate.Caption, lblDocDate.Caption, DATECMP_LESSER) Then
      mLock.UnlockUI
      If Mskdate(2).Enabled And Mskdate(2).Visible Then
         Mskdate(2).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtNoticeDocNo.Text, "เลขที่ประกาศ", 1, 20, True) Then
      mLock.UnlockUI
      If txtNoticeDocNo.Enabled Then txtNoticeDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(Mskdate(1).Text, lblNoticeDate.Caption, True, True) Then
      mLock.UnlockUI
      If Mskdate(1).Visible And Mskdate(1).Enabled Then
         Mskdate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Date_Compare(Mskdate(1).Text, Mskdate(0).Text, lblNoticeDate.Caption, lblDocDate.Caption, DATECMP_GREATER) Then
      mLock.UnlockUI
      If Mskdate(1).Enabled And Mskdate(1).Visible Then
         Mskdate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboBidderName.Text, "ชื่อผู้ประมูลได้", 1, 100, True) Then
      mLock.UnlockUI
      If cboBidderName.Enabled Then cboBidderName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtAnnErnAmt.Text, "จำนวนเงินหลักประกัน", True, True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(txtAnnErnAmt)
      GoTo BEFORE_EXIT
   End If
   
   If chkNotePayType.value = CHK_TRUE Then
      If Not AccValidate_Number(txtNoteErnPercent.Text, "สัดส่วนการแบ่งชำระ", True, True) Then
         mLock.UnlockUI
         If txtNoteErnPercent.Enabled Then txtNoteErnPercent.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If grdData.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดอาคารสถานที่ อย่างน้อย 1 รายการ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTotalPrice.Enabled Then txtTotalPrice.SetFocus
      GoTo BEFORE_EXIT
   End If
      

   ValidateHead = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHead")
   Err.Raise gErrhandler.LastErrNo, "ValidateHead", gErrhandler.LastErrMsg
End Function

Private Function ConfirmDoc() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   ConfirmDoc = False
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CUT_ASSET_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "B") Then GoTo BEFORE_EXIT
    
   If Not modUtil.CallService(gSaSc, "A4_ConfCutAssetDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   ConfirmDoc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmDoc")
   Err.Raise gErrhandler.LastErrNo, "ConfirmDoc", gErrhandler.LastErrMsg
End Function

Private Sub Calsum()
On Error GoTo ErrHandle
Dim i As Long
Dim sSum  As Double

   sSum = 0
   For i = 0 To mCArray.ItemCount - 1
     sSum = sSum + CDbl(UnFormat_Number(mCArray(i + 1, COL.PRICE)))
   Next i

   txtTotalPrice.Text = Format_Number(CStr(sSum))
   If txtTotalPrice.Text = Format_Number(CDbl(0)) Then
      txtTotalPrice.Text = "0.00"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calsum")
   Err.Raise gErrhandler.LastErrNo, "Calsum", gErrhandler.LastErrMsg
End Sub

Private Function CancelCutAsset(pServiceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   CancelCutAsset = False
     
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
     
   If Not SASDAddVar(gSaSc, pSASD, "DATA_OPTION", "B") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", pServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CUT_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A4_CancelCutAsset", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   CancelCutAsset = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelCutAsset")
   Err.Raise gErrhandler.LastErrNo, "CancelCutAsset", gErrhandler.LastErrMsg
End Function

Private Function CancelDoc() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   CancelDoc = False
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CUT_ASSET_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "B") Then GoTo BEFORE_EXIT
    
   If Not modUtil.CallService(gSaSc, "A4_CancelCutAssetDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   CancelDoc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelDoc")
   Err.Raise gErrhandler.LastErrNo, "ConfirmDoc", gErrhandler.LastErrMsg
End Function

Private Sub txtBuildIDAccs407_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtBuildTypeName.Text = ""
   txtBuildNameAccs407.Text = ""



BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBuildIDAccs407_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtBuildIDAccs407_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtBuildIDAccs407.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขครุภัณฑ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If


   If Not LoadBuild Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBuildIDAccs407_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNoAccs407_Change()
On Error GoTo ErrHandle
   
   If iMode <> Ready Then
      GoTo BEFORE_EXIT
   End If

   Call ClearAll(False)
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   iMode = Initial
   iModeList = Initial
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNoAccs407_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNoAccs407_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = Edit Or iMode = Add Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNoAccs407.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่เอกสารตัดทะเบียนคุม", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   mDoc_no = Trim$(txtDocNoAccs407.Text)
   lookup = 1
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
   
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNoAccs407_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray(grdData.row, COL.BUILD_ID) = txtBuildIDAccs407.tag
   mCArray(grdData.row, COL.BUILD_NAME) = ClearNewLine(txtBuildNameAccs407.Text)
   mCArray(grdData.row, COL.BUILD_NO) = ClearNewLine(txtBuildIDAccs407.Text)
   mCArray(grdData.row, COL.PRICE_MIN) = txtPriceMin.Text
   mCArray(grdData.row, COL.PRICE) = ClearNewLine(txtPriceAccs407.Text)
   
   Call mCGridEX.RefreshRowIndex(grdData.row)
   
   Calsum

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadBuild() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData
   Dim lngSin As Long
   Dim lngSout As Long

   LoadBuild = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUILD_NO", txtBuildIDAccs407.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_SrhAssetBuild", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .init(gSaSc, ColumnPipe, 1, GCOL.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(GCOL.BUILD_ID, "BUILD_ID")
      Call .SetValue(GCOL.BUILD_NAME, "BUILD_NAME")
      Call .SetValue(GCOL.BUILD_NO, "BUILD_NO")
      Call .SetValue(GCOL.PRICE, "PRICE")
      Call .SetValue(GCOL.BUILD_TYPE_NAME, "BUILD_TYPE_NAME")
      Call .SetValue(GCOL.RECEIVE_DATE, "RECEIVE_DATE")

      For i = 1 To 1
         txtBuildIDAccs407.tag = .GetValue(GCOL.BUILD_ID)
         txtBuildNameAccs407.Text = .GetValue(GCOL.BUILD_NAME)
         txtBuildIDAccs407.Text = .GetValue(GCOL.BUILD_NO)
         txtBuildTypeName.Text = .GetValue(GCOL.BUILD_TYPE_NAME)
      Next i
   End With


   LoadBuild = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadBuild")
   Err.Raise gErrhandler.LastErrNo, "LoadBuild", gErrhandler.LastErrMsg
End Function



Private Sub txtNoteErnPercent_Change()
On Error GoTo ErrHandle

   Call ComputeNoteErnAmt
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNoteErnPercent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ComputeNoteErnAmt()
   Dim totalPrice As Double
   Dim percent As Double
   Dim noteErnAmt As Double
   
   totalPrice = ToDbl(UnFormat_Number(txtTotalPrice.Text))
   percent = ToDbl(txtNoteErnPercent.Text)
   noteErnAmt = 0
   If totalPrice > 0 Then
      noteErnAmt = totalPrice * percent / 100
   End If
   txtNoteErnAmt.Text = Format_Number(noteErnAmt)

End Sub


Private Sub txtTotalPrice_Change()
On Error GoTo ErrHandle
   
   ComputeNoteErnAmt
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNoteErnPercent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

