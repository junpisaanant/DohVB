VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS406 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7725
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7725
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelToCashier 
      Caption         =   "ยกเลิกส่งการเงิน"
      Height          =   375
      Left            =   5520
      TabIndex        =   47
      Top             =   7410
      Width           =   1425
   End
   Begin VB.CommandButton cmdCancelP126 
      Caption         =   "ยกเลิก พ.1-26"
      Height          =   375
      Left            =   6970
      TabIndex        =   49
      Top             =   6735
      Width           =   1425
   End
   Begin VB.CommandButton cmdUndoCancelP126 
      Caption         =   "Undo ยกเลิก พ.1-26"
      Height          =   375
      Left            =   6970
      TabIndex        =   48
      Top             =   6735
      Width           =   1665
   End
   Begin VB.CommandButton cmdToCashier 
      Caption         =   "ส่งการเงิน"
      Height          =   375
      Left            =   5520
      TabIndex        =   46
      Top             =   7200
      Width           =   1425
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   44
      Top             =   6735
      Width           =   1425
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   42
      Top             =   6735
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6705
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Height          =   1350
         Left            =   90
         TabIndex        =   6
         Top             =   4830
         Width           =   11505
         Begin EMS.SmartTextBox txtOffEqType 
            Height          =   315
            Left            =   5545
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   210
            Width           =   3855
            _ExtentX        =   6800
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
         Begin EMS.SmartTextBox txtPriceMin 
            Height          =   315
            Left            =   8100
            TabIndex        =   57
            Top             =   930
            Width           =   1300
            _ExtentX        =   2302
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
         Begin VB.CheckBox chkPriceFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "กำหนดราคาขายเอง"
            Height          =   315
            Left            =   1680
            TabIndex        =   54
            Top             =   930
            Value           =   1  'Checked
            Width           =   1800
         End
         Begin VB.CommandButton cmdAsset 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   3540
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   10
            Top             =   870
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtPrice 
            Height          =   315
            Left            =   4830
            TabIndex        =   7
            Top             =   930
            Width           =   1300
            _ExtentX        =   2302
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
         Begin EMS.SmartTextBox txtOffEqName 
            Height          =   315
            Left            =   1680
            TabIndex        =   8
            Top             =   570
            Width           =   7720
            _ExtentX        =   13626
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtOffEqid 
            Height          =   315
            Left            =   1680
            TabIndex        =   9
            Top             =   210
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   56
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdEditlist 
            Caption         =   "แก้ไขรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   55
            Top             =   540
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancellist 
            Caption         =   "ยกเลิกรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   14
            Top             =   540
            Width           =   1335
         End
         Begin VB.CommandButton cmdSaveList 
            Caption         =   "บันทึกรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   13
            Top             =   210
            Width           =   1335
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   285
            Left            =   9960
            TabIndex        =   12
            Top             =   210
            Width           =   1335
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคาประเมินขั้นต่ำ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6740
            TabIndex        =   53
            Top             =   990
            Width           =   1305
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   9520
            TabIndex        =   52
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
            Left            =   390
            TabIndex        =   19
            Top             =   270
            Width           =   1200
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6210
            TabIndex        =   18
            Top             =   990
            Width           =   285
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4360
            TabIndex        =   17
            Top             =   270
            Width           =   1110
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   840
            TabIndex        =   16
            Top             =   630
            Width           =   750
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคาจำหน่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3825
            TabIndex        =   15
            Top             =   990
            Width           =   915
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสาร"
         Height          =   2235
         Left            =   90
         TabIndex        =   29
         Top             =   150
         Width           =   11505
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   2
            Left            =   10335
            Style           =   1  'Graphical
            TabIndex        =   69
            Top             =   300
            Width           =   375
         End
         Begin VB.ComboBox cboBidderName 
            Height          =   315
            ItemData        =   "frmACCS406.frx":0000
            Left            =   1890
            List            =   "frmACCS406.frx":0002
            TabIndex        =   68
            Top             =   1020
            Width           =   5415
         End
         Begin VB.CheckBox chkNotePayType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "แบ่งชำระ"
            Height          =   285
            Left            =   3660
            TabIndex        =   59
            Top             =   1395
            Width           =   1035
         End
         Begin EMS.SmartTextBox txtNoteErnPercent 
            Height          =   315
            Left            =   4710
            TabIndex        =   58
            Top             =   1380
            Width           =   465
            _ExtentX        =   820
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
         Begin EMS.SmartTextBox txtTotalPriceAccs406 
            Height          =   315
            Left            =   1890
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   1380
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   6900
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   6900
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   300
            Width           =   375
         End
         Begin VB.CommandButton cmdDocno 
            Caption         =   "..."
            Height          =   315
            Left            =   3930
            TabIndex        =   32
            Top             =   300
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRemarkAccs406 
            Height          =   315
            Left            =   1890
            TabIndex        =   30
            Top             =   1750
            Width           =   9280
            _ExtentX        =   16378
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
         Begin EMS.SmartTextBox txtDocNoAccs406 
            Height          =   315
            Left            =   1890
            TabIndex        =   31
            Top             =   300
            Width           =   1995
            _ExtentX        =   3519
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
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   0
            Left            =   5730
            TabIndex        =   35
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
            Left            =   5730
            TabIndex        =   36
            Top             =   660
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtNoteErnAmt 
            Height          =   315
            Left            =   6600
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   1380
            Width           =   1335
            _ExtentX        =   2355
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
         Begin EMS.SmartTextBox txtNoticeDocNo 
            Height          =   315
            Left            =   1890
            TabIndex        =   62
            Top             =   660
            Width           =   1995
            _ExtentX        =   3519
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
            Left            =   9165
            TabIndex        =   66
            Top             =   660
            Width           =   1550
            _ExtentX        =   2725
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
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   2
            Left            =   9165
            TabIndex        =   70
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
            Left            =   10820
            TabIndex        =   72
            Top             =   720
            Width           =   285
         End
         Begin VB.Label lblDisposalDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จำหน่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8205
            TabIndex        =   71
            Top             =   360
            Width           =   885
         End
         Begin VB.Label lblPayStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "การชำระเงิน : "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   10150
            TabIndex        =   67
            Top             =   1080
            Width           =   1020
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินหลักประกัน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7530
            TabIndex        =   65
            Top             =   720
            Width           =   1560
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้ประมูลได้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   855
            TabIndex        =   64
            Top             =   1080
            Width           =   960
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ประกาศ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   885
            TabIndex        =   63
            Top             =   720
            Width           =   930
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "%  เป็นจำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5250
            TabIndex        =   60
            Top             =   1440
            Width           =   1275
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคารวม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1185
            TabIndex        =   51
            Top             =   1440
            Width           =   630
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1140
            TabIndex        =   40
            Top             =   1810
            Width           =   675
         End
         Begin VB.Label lblNoticeDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5175
            TabIndex        =   39
            Top             =   720
            Width           =   480
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4830
            TabIndex        =   38
            Top             =   360
            Width           =   825
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-26"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   945
            TabIndex        =   37
            Top             =   360
            Width           =   870
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   90
         TabIndex        =   20
         Top             =   6150
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   630
            TabIndex        =   21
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
            TabIndex        =   22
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
            TabIndex        =   23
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
            TabIndex        =   24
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   28
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   27
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   26
            Top             =   180
            Width           =   855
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
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2415
         Left            =   90
         TabIndex        =   41
         Top             =   2415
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
         FormatStyle(1)  =   "frmACCS406.frx":0004
         FormatStyle(2)  =   "frmACCS406.frx":0160
         FormatStyle(3)  =   "frmACCS406.frx":0210
         FormatStyle(4)  =   "frmACCS406.frx":02C4
         FormatStyle(5)  =   "frmACCS406.frx":039C
         FormatStyle(6)  =   "frmACCS406.frx":0454
         FormatStyle(7)  =   "frmACCS406.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmACCS406.frx":0554
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   4
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   3
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   1
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   43
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelApprove 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   45
      Top             =   7000
      Width           =   1425
   End
End
Attribute VB_Name = "frmACCS406"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS406"
Private Const SCREEN_ID = "ACCS406"
Private Const TITLE_NAME = " ตัดทะเบียนคุมสินทรัพย์กลุ่มเครื่องใช้สำนักงาน"
Private CountAct As Long

Private iMode As Enum_ScrMode
Private iModeList As Enum_ScrMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mDoc_id As String
Private mDoc_no As String
Private mBuild_No As String
Private mBuild_Name As String
Private mOffTypeData() As OffEqType
Private mCreditorData() As CreditorType
Private mConfirm As String
Private mPayStatus As String
Private mAnnErnStatus As String
Private mCanCancelP126 As String
Private lookup As Integer

Private Enum COL
   SEQ
   OFF_EQ_NO
   OFF_EQ_NAME
   PRICE_MIN
   PRICE
   OFF_EQ_ID
   OFF_EQ_TYPE_ID
   OFF_EQ_TYPE_NAME
   FIX_PRICE_FLAG
   count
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
      mCGridEx.Rebind
   End If

   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   Call setHeader(True)
   chkNotePayType.value = CHK_FALSE
   txtDocNoAccs406.SetFocus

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

'===============================

   iModeList = Add
   Call ClearField
   Call SetListMode(iModeList)
   Call setControl(True)

'===============================

   txtPrice.Enabled = True
   txtPriceMin.Enabled = True
   chkPriceFlag.Enabled = True
   cmdAsset.SetFocus
   
'===============================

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
   txtDocNoAccs406.Text = mDoc_no
   'txtDocNoAccs406.tag = mDoc_id
   Dim sDetail As String
   sDetail = "ยกเลิกยืนยัน ตัดทะเบียนคุมสินทรัพย์เครื่องใช้สำนักงาน"

   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT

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

'===============================
   If grdData.rowCount > 0 Then
      Call FocusGrid
      cmdDeleteList.Enabled = True
      If grdData.Enabled Then grdData.SetFocus
   Else
      Call ClearField
      cmdDeleteList.Enabled = False
      If cmdAddList.Enabled Then cmdAddList.SetFocus
   End If
'===============================
   iModeList = Ready
   Call SetListMode(iModeList)
   Call setControl(True)
   Call Calsum
'===============================
   cmdAsset.Enabled = False
   If grdData.rowCount = 0 Then Call setControl(False)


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

   Dim frm As frmACCS406_1

   Set frm = New frmACCS406_1
   frm.show vbModal

   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If

   txtOffEqName.Text = frm.P_OFF_EQ_NAME
   txtOffEqid.tag = frm.P_OFF_EQ_ID
   txtOffEqid.Text = frm.P_OFF_EQ_NO
   txtOffEqType.Text = frm.P_OFF_EQ_TYPE_NAME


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

   txtDocNoAccs406.Text = mDoc_no
   'txtDocNoAccs406.tag = mDoc_id

   Dim sDetail As String
   sDetail = " ยืนยัน ตัดทะเบียนคุมสินทรัพย์เครื่องใช้สำนักงาน"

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
   sDetail = ""

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT

   Call ClearAll
   txtDocNoAccs406.Text = ""
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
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
   sDetail = "รายละเอียดสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน "

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT


   mCArray.Remove (grdData.row)
   mCGridEx.Rebind

   If grdData.rowCount > 0 Then
      Call FocusGrid
      cmdDeleteList.Enabled = True
   Else
      Call ClearField
      cmdDeleteList.Enabled = False
      iModeList = Ready
      Call SetListMode(iModeList)
   End If
   Call setControl(grdData.rowCount <> 0)
   Call Calsum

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

   Dim frm As frmACCS406s

   Set frm = New frmACCS406s
   frm.show vbModal

   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If

   mDoc_id = frm.P_DOC_ID
   mDoc_no = frm.P_DOC_NO

   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If

'   txtDocNoAccs406.Text = frm.P_DOC_NO
'   mDoc_no = frm.P_DOC_NO
'   mDoc_id = frm.P_DOC_ID
'   txtRemarkAccs406.Text = frm.P_REMARK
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
   Call setControl(True)
   Call FocusGrid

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
   
   If iMode = Add Or iMode = Edit Then
      If grdData.rowCount = 0 Then
      Call MsgBox("กรุณาระบุข้อมูลรายละเอียดสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน อย่างน้อย 1 รายการ", vbOKOnly, "ข้อความเตือน")
      GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   mDoc_no = Trim$(txtDocNoAccs406.Text)

   iMode = Ready
   iModeList = Initial
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
   mDoc_no = Trim$(txtDocNoAccs406.Text)
   'mDoc_id = txtDocNoAccs406.tag
   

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
         pData(COL.OFF_EQ_ID) = txtOffEqid.tag
         pData(COL.OFF_EQ_NO) = txtOffEqid.Text
         pData(COL.OFF_EQ_NAME) = txtOffEqName.Text
         pData(COL.PRICE_MIN) = txtPriceMin.Text
         pData(COL.PRICE) = txtPrice.Text
         pData(COL.OFF_EQ_TYPE_NAME) = txtOffEqType.Text

         If chkPriceFlag.value = vbChecked Then
         pData(COL.FIX_PRICE_FLAG) = "Y"
         Else: pData(COL.FIX_PRICE_FLAG) = "N"
         End If

    str = txtOffEqid.Text

   mCArray.Add pData
   mCGridEx.Rebind

   grdData.row = mCArray.FindPattern(COL.OFF_EQ_NO, str)
   
   Call Calsum
   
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

   Dim frm As frmACCS406s

   Set frm = New frmACCS406s
   frm.show vbModal

   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If

   mDoc_id = frm.P_DOC_ID
   mDoc_no = frm.P_DOC_NO

   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If

'   txtDocNoAccs406.Text = frm.P_DOC_NO
'   'txtDocNoAccs406.tag = frm.P_DOC_ID
'   txtRemarkAccs406.Text = frm.P_REMARK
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

Private Sub cmdToCashier_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim sRow As String
   sRow = grdData.row

   txtDocNoAccs406.Text = mDoc_no
   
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

   txtDocNoAccs406.Text = mDoc_no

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
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(2).Picture = LoadResPicture("CALENDAR", 0)
   iMode = Initial
   iModeList = Initial
   lookup = 0
   
   cmdCancelApprove.Top = cmdApprove.Top
   cmdToCashier.Top = cmdApprove.Top
   cmdCancelToCashier.Top = cmdApprove.Top
   mCanCancelP126 = ""

   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   'txtDocNoAccs406.tag = "SEARCH"
   cmdDocno.tag = "SEARCH"
   cmdApprove.tag = "APPROVE"
   cmdCancelApprove.tag = "CANCEL"
   cmdToCashier.tag = "SEND"
   cmdCancelToCashier.tag = "CANCEL_SEND"
   cmdCancelP126.tag = "CANCEL_P126"
   cmdUndoCancelP126.tag = "UNDO_CANCEL_P126"

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SetTabIndex
   Call LoadCboData
   Call setHeader(False)
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   Call SetMode(Me, iMode)

   chkNotePayType.value = False

   txtOffEqid.Enabled = False
   txtOffEqName.Enabled = False
   txtPrice.Enabled = False
   txtPriceMin.Enabled = False
   chkPriceFlag.Enabled = False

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
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจำหน่าย", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "build_id", 0, jgexAlignRight)

   m_TotalWidth = 24
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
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
   If Not modUtil.CallService(gSaSc, "A4_GetCutAssetOffDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT_N"))

   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")

   mConfirm = SASDGetValue(gSaSc, rcode, "DOC_STATUS")

   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   txtTotalPriceAccs406.Text = SASDGetValue(gSaSc, rcode, "TOTAL_PRICE")
   txtDocNoAccs406.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   
   If lookup = 1 Then
      txtDocNoAccs406.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
      mDoc_id = SASDGetValue(gSaSc, rcode, "CUT_OFF_EQ_DOC_ID")
      mDoc_no = Trim$(txtDocNoAccs406.Text)
      
      lookup = 0
   End If

   txtRemarkAccs406.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   Mskdate(0).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   Mskdate(2).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE"))
   txtNoticeDocNo.Text = SASDGetValue(gSaSc, rcode, "NOTICE_DOC_NO")
   Mskdate(1).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "NOTICE_DOC_DATE"))
   cboBidderName.Text = SASDGetValue(gSaSc, rcode, "BIDDER_NAME")
   txtAnnErnAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "ANN_ERN_AMT"))
   mCanCancelP126 = SASDGetValue(gSaSc, rcode, "CAN_CANCEL_P126")
   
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
   
   If rowCount > 0 Then
      Set cls = New clsPipeData

      Call cls.init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)

      Call cls.SetValue(COL.OFF_EQ_ID, "OFF_EQ_ID")
      Call cls.SetValue(COL.OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call cls.SetValue(COL.OFF_EQ_NO, "OFF_EQ_NO")
      Call cls.SetValue(COL.OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      Call cls.SetValue(COL.OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call cls.SetValue(COL.PRICE, "PRICE")
      Call cls.SetValue(COL.PRICE_MIN, "PRICE_MIN")
      Call cls.SetValue(COL.FIX_PRICE_FLAG, "FIX_PRICE_FLAG")

      For i = 0 To rowCount - 1
         pData(COL.SEQ) = i + 1
         pData(COL.OFF_EQ_ID) = cls.GetValue(COL.OFF_EQ_ID)
         pData(COL.OFF_EQ_NAME) = cls.GetValue(COL.OFF_EQ_NAME)
         pData(COL.OFF_EQ_NO) = cls.GetValue(COL.OFF_EQ_NO)
         pData(COL.OFF_EQ_TYPE_ID) = cls.GetValue(COL.OFF_EQ_TYPE_ID)
         pData(COL.OFF_EQ_TYPE_NAME) = cls.GetValue(COL.OFF_EQ_TYPE_NAME)
         pData(COL.PRICE) = Format_Number(cls.GetValue(COL.PRICE))
         pData(COL.PRICE_MIN) = Format_Number(cls.GetValue(COL.PRICE_MIN))
         pData(COL.FIX_PRICE_FLAG) = cls.GetValue(COL.FIX_PRICE_FLAG)
         mCArray.Add pData
      Next i
   End If

   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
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
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS406 = Nothing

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

   txtOffEqid.Text = ""
   txtOffEqName.Text = ""
   txtPrice.Text = ""
   txtPriceMin.Text = ""
   txtOffEqType.Text = ""
   chkPriceFlag = vbChecked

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
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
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
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.Visible = True
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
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
                  cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
                  cmdApprove.Visible = True
               Else
                  cmdApprove.Enabled = False
                  cmdApprove.Visible = True
               End If
            End If
         End If
       
   End Select

' ---------------- CONTROL ---------------
   Select Case Mode
      Case Initial
         Call setControl(False)
         Call setHeader(False)
         cmdDocno.Enabled = True

      Case Add
         Call setControl(False)
         Call setHeader(True)
         cmdDocno.Enabled = False

      Case Edit
         Call setControl(False)
         Call setHeader(True)
         cmdDocno.Enabled = False

      Case Ready
         Call setControl(False)
         Call setHeader(False)
         cmdDocno.Enabled = True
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
   txtPrice.Enabled = pFlag
   chkPriceFlag.Enabled = pFlag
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
   txtRemarkAccs406.Enabled = pFlag
   txtNoticeDocNo.Enabled = pFlag
   cboBidderName.Enabled = pFlag
   txtAnnErnAmt.Enabled = pFlag
   chkNotePayType.Enabled = pFlag
   txtNoteErnPercent.Enabled = pFlag And (chkNotePayType.value = CHK_TRUE)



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
         cmdAddList.Visible = False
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


      txtOffEqid.tag = mCArray(row, COL.OFF_EQ_ID)
      txtOffEqid.Text = mCArray(row, COL.OFF_EQ_NO)
      txtOffEqName.Text = mCArray(row, COL.OFF_EQ_NAME)
      txtPrice.Text = mCArray(row, COL.PRICE)
      txtPriceMin.Text = mCArray(row, COL.PRICE_MIN)
      txtOffEqType.Text = mCArray(row, COL.OFF_EQ_TYPE_NAME)

      If mCArray(row, COL.FIX_PRICE_FLAG) = "Y" Then
      chkPriceFlag.value = vbChecked
      Else: chkPriceFlag.value = vbUnchecked
      End If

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
         mCGridEx.Rebind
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
   
   If iMode <> Initial Then
      txtDocNoAccs406.Text = mDoc_no
      'txtDocNoAccs406.tag = mDoc_id
   End If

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

   sDOC_NO = Trim$(txtDocNoAccs406.Text)
   sDOC_DATE = DateDMY2YMD(Mskdate(0).Text)
   sDISPOSAL_DATE = DateDMY2YMD(Mskdate(2).Text)
   sRemark = Trim$(txtRemarkAccs406.Text)
   sROW_COUNT = mCArray.ItemCount
   sTotalPrice = Trim$(txtTotalPriceAccs406.Text)
   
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
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE", sDISPOSAL_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_PRICE", CDbl(UnFormat_Number(sTotalPrice))) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "NOTICE_DOC_NO", sNoticeDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTICE_DOC_DATE", sNoticeDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ANN_ERN_AMT", sAnnErnAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BIDDER_NAME", sBidderName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_PAY_TYPE", sNotePayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_ERN_PERCENT", sNoteErnPercent) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NOTE_ERN_AMT", sNoteErnAmt) Then GoTo BEFORE_EXIT

   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_CNT_N", sROW_COUNT) Then GoTo BEFORE_EXIT

   For i = 0 To sROW_COUNT - 1
     If Not SASDAddVar_Array(gSaSc, pSASD, "OFF_EQ_ID", mCArray(i + 1, COL.OFF_EQ_ID), i) Then GoTo BEFORE_EXIT
     If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE", UnFormat_Number(mCArray(i + 1, COL.PRICE)), i) Then GoTo BEFORE_EXIT
     If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE_MIN", UnFormat_Number(mCArray(i + 1, COL.PRICE_MIN)), i) Then GoTo BEFORE_EXIT
     If Not SASDAddVar_Array(gSaSc, pSASD, "FIX_PRICE_FLAG", mCArray(i + 1, COL.FIX_PRICE_FLAG), i) Then GoTo BEFORE_EXIT
   Next i

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A4_InsCutAssetOffDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      
      mDoc_id = SASDGetValue(gSaSc, rcode, "CUT_OFF_EQ_DOC_ID")
      
   Else: iMode = Edit
      If Not SASDAddVar(gSaSc, pSASD, "CUT_OFF_EQ_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A4_UpdCutAssetOffDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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
   If Not SASDAddVar(gSaSc, pSASD, "CUT_OFF_EQ_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A4_DelCutAssetOffDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

         If txtOffEqid.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขครุภัณฑ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cmdAsset.Enabled Then cmdAsset.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If txtOffEqName.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อประเภทเครื่องใช้สำนักงาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cmdAsset.Enabled Then cmdAsset.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Number(txtPrice.Text, "ราคาจำหน่าย", True) Then
            mLock.UnlockUI
            If txtPrice.Enabled Then txtPrice.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Number(txtPriceMin.Text, "ราคาประเมินขั้นต่ำ", True) Then
            mLock.UnlockUI
            If txtPriceMin.Enabled Then txtPriceMin.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         
         If CDbl(UnFormat_Number(txtPrice.Text)) < CDbl(UnFormat_Number(txtPriceMin.Text)) Then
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

         If Not ChkDupGridData(mCArray, txtOffEqid.Text, i, COL.OFF_EQ_NO, "หมายเลขครุภัณฑ์เครื่องใช้สำนักงาน") Then
            mLock.UnlockUI
            If txtOffEqName.Enabled Then txtOffEqName.SetFocus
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
   txtDocNoAccs406.tabIndex = Index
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
   txtTotalPriceAccs406.tabIndex = Index
   Index = Index + 1
   chkNotePayType.tabIndex = Index
   Index = Index + 1
   txtNoteErnPercent.tabIndex = Index
   Index = Index + 1
   txtNoteErnAmt.tabIndex = Index
   Index = Index + 1
   txtRemarkAccs406.tabIndex = Index
   Index = Index + 1
   
   txtOffEqid.tabIndex = Index
   Index = Index + 1
   cmdAsset.tabIndex = Index
   Index = Index + 1
   txtOffEqType.tabIndex = Index
   Index = Index + 1
   txtOffEqName.tabIndex = Index
   Index = Index + 1
   chkPriceFlag.tabIndex = Index
   Index = Index + 1
   txtPrice.tabIndex = Index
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

Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle

   'Call LoadCboSelectCreditorName(cboBidderName, mCreditorData, gUser.ORG_ID, True, True)
   Call LoadCboCreditorName(cboBidderName, mCreditorData, gUser.ORG_ID, False, True)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function

Private Sub ClearAll()
On Error GoTo ErrHandle

   Dim obj As control

   For Each obj In Me
   
   If iMode = Ready Then
      If obj.name = "txtDocNoAccs406" Then
         
      End If
   End If
   
   
   If TypeOf obj Is SmartTextBox Then
      obj.Text = ""
   End If
   
   If TypeOf obj Is MaskEdBox Then
      obj.Text = gConstMskDate
   End If
   
    If TypeOf obj Is CheckBox Then
      obj.value = vbChecked
   End If
   
   Next obj
   
   Mskdate(0).Text = gConstMskDate
   Mskdate(1).Text = gConstMskDate
   cboBidderName.Text = ""
   txtOffEqType.Text = ""
   chkNotePayType.value = CHK_FALSE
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

   If txtDocNoAccs406.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ พ.1-26 ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNoAccs406.Enabled Then txtDocNoAccs406.SetFocus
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

   If txtTotalPriceAccs406.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรุณาระบุข้อมูลรายละเอียดสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน อย่างน้อย 1 รายการ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTotalPriceAccs406.Enabled Then txtTotalPriceAccs406.SetFocus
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
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "O") Then GoTo BEFORE_EXIT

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

Private Function CancelCutAsset(pServiceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   CancelCutAsset = False
     
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
     
   If Not SASDAddVar(gSaSc, pSASD, "DATA_OPTION", "C") Then GoTo BEFORE_EXIT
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

Private Function SendToCashier(ByVal pSendFlag As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   SendToCashier = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CUT_ASSET_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "O") Then GoTo BEFORE_EXIT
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

Private Function CancelDoc() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   CancelDoc = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CUT_ASSET_DOC_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "O") Then GoTo BEFORE_EXIT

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

Private Sub ClearHeader(Optional ExceptDocNo As Boolean)
On Error GoTo ErrHandle

   If Not ExceptDocNo Then
      txtDocNoAccs406.Text = ""
   End If
   
   Mskdate(0).Text = gConstMskDate
   
   txtNoticeDocNo.Text = ""
   Mskdate(1).Text = gConstMskDate
   
   cboBidderName.Text = ""
   txtAnnErnAmt.Text = ""
   
   txtRemarkAccs406.Text = ""
   txtTotalPriceAccs406.Text = ""
   
   chkNotePayType.value = CHK_FALSE
   txtNoteErnPercent.Text = ""
   txtNoteErnAmt.Text = ""
   
   txtCreateDate.Text = ""
   txtCreateUser.Text = ""
      
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearHeader", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   txtOffEqid.Text = ""
   txtOffEqid.tag = ""
   
   txtOffEqName.Text = ""
   txtOffEqType.Text = ""
   chkPriceFlag.value = vbChecked
   
   txtPrice.Text = ""
   txtPriceMin.Text = ""
   lblPayStatus.Caption = "การชำระเงิน : "

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNoAccs406_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
      
   If iMode = Add Or iMode = Edit Then
      GoTo BEFORE_EXIT
   End If
   
   If mDoc_id = "" Then
      GoTo BEFORE_EXIT
   End If
   
   mDoc_id = ""
   ClearHeader (True)
   ClearDetail

   iMode = Initial
   iModeList = Initial
      
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNoAccs406_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNoAccs406_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   If iMode = Edit Or iMode = Add Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   

      If Len(Trim$(txtDocNoAccs406.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ พ.1-26", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
      End If

   mDoc_no = Trim$(txtDocNoAccs406.Text)
   
   lookup = 1
   If Not LoadData Then
       iMode = Initial
       iModeList = Initial
      Call SetLocalMode(iMode)
      Call SetListMode(iModeList)
      Call ClearAll
      GoTo BEFORE_EXIT
   End If

   iMode = Ready
   Call SetLocalMode(iMode)

   'txtDocNoAccs406.tag = mDoc_id

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNoAccs406_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Calsum()
On Error GoTo ErrHandle
Dim i As Long
Dim sSum  As Double

   sSum = 0
   For i = 0 To mCArray.ItemCount - 1
     sSum = sSum + CDbl(UnFormat_Number(mCArray(i + 1, COL.PRICE)))
   Next i

   txtTotalPriceAccs406.Text = Format_Number(CStr(sSum))
   If txtTotalPriceAccs406.Text = Format_Number(CDbl(0)) Then
      txtTotalPriceAccs406.Text = "0.00"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calsum")
   Err.Raise gErrhandler.LastErrNo, "Calsum", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

Dim iRow As Integer

   iRow = grdData.row

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If chkPriceFlag.value Then
      mCArray(grdData.row, COL.FIX_PRICE_FLAG) = "Y"
   Else
      mCArray(grdData.row, COL.FIX_PRICE_FLAG) = "N"
   End If
   
   mCArray(grdData.row, COL.OFF_EQ_ID) = ClearNewLine(txtOffEqid.tag)
   mCArray(grdData.row, COL.OFF_EQ_NO) = ClearNewLine(txtOffEqid.Text)
   mCArray(grdData.row, COL.OFF_EQ_NAME) = ClearNewLine(txtOffEqName.Text)
   mCArray(grdData.row, COL.PRICE) = ClearNewLine(txtPrice.Text)
   mCArray(grdData.row, COL.PRICE_MIN) = ClearNewLine(txtPriceMin.Text)

   mCGridEx.Rebind
   
   Call Calsum
   
   grdData.row = iRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ComputeNoteErnAmt()
   Dim totalPrice As Double
   Dim percent As Double
   Dim noteErnAmt As Double
   
   totalPrice = ToDbl(UnFormat_Number(txtTotalPriceAccs406.Text))
   percent = ToDbl(txtNoteErnPercent.Text)
   noteErnAmt = 0
   If totalPrice > 0 Then
      noteErnAmt = totalPrice * percent / 100
   End If
   txtNoteErnAmt.Text = Format_Number(noteErnAmt)

End Sub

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

Private Sub txtTotalPriceAccs406_Change()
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

