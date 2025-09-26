VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS312 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7845
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12375
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7845
   ScaleWidth      =   12375
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDownload 
      Caption         =   "ตัวอย่างไฟล์"
      Height          =   375
      Left            =   7360
      TabIndex        =   70
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   30
      Top             =   6720
      Visible         =   0   'False
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   29
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   28
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4050
      TabIndex        =   27
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9030
      TabIndex        =   26
      Top             =   6720
      Visible         =   0   'False
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   25
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   24
      Top             =   6720
      Width           =   1300
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6720
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกจ่ายเงินในระบบ GFMIS (ขจ.05)"
         Height          =   615
         Left            =   2070
         TabIndex        =   71
         Top             =   2220
         Width           =   5010
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   3
            Left            =   4425
            Style           =   1  'Graphical
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   3300
            TabIndex        =   73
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
         Begin EMS.SmartTextBox txtSAPR3 
            Height          =   315
            Left            =   1395
            TabIndex        =   75
            Top             =   240
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999999999
            MaxLength       =   10
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin VB.Label lblSAPR3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ SAP R/3 "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   76
            Top             =   300
            Width           =   1095
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   3
            Left            =   2940
            TabIndex        =   74
            Top             =   300
            Width           =   315
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00FFFFFF&
         Height          =   1275
         Left            =   90
         TabIndex        =   46
         Top             =   4920
         Width           =   11460
         Begin VB.CommandButton cmdImport 
            Caption         =   "นำเข้าไฟล์"
            Height          =   315
            Left            =   8560
            TabIndex        =   69
            Top             =   885
            Width           =   1335
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   58
            Top             =   885
            Width           =   1335
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   61
            Top             =   540
            Width           =   1335
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   60
            Top             =   540
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   59
            Top             =   885
            Width           =   1335
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   57
            Top             =   195
            Width           =   1335
         End
         Begin MSMask.MaskEdBox mskRecAcNo 
            Height          =   315
            Left            =   2715
            TabIndex        =   53
            Top             =   195
            Width           =   1600
            _ExtentX        =   2831
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   20
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAccountName 
            Height          =   315
            Left            =   2715
            TabIndex        =   55
            Top             =   540
            Width           =   6765
            _ExtentX        =   11933
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtTransAmt 
            Height          =   315
            Left            =   7875
            TabIndex        =   62
            Top             =   195
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtDetail 
            Height          =   315
            Left            =   2715
            TabIndex        =   64
            Top             =   885
            Width           =   5720
            _ExtentX        =   10081
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.Label lblDetail 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียด (Reference No.)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   65
            Top             =   945
            Width           =   1995
         End
         Begin VB.Label lblTransAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่โอน (Transfer Amount)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5325
            TabIndex        =   63
            Top             =   255
            Width           =   2460
         End
         Begin VB.Label lblAccountName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้รับ (Receiver Name)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   885
            TabIndex        =   56
            Top             =   605
            Width           =   1740
         End
         Begin VB.Label lblRecAcNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่บัญชีผู้รับ (Receiving A/C No.)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   54
            Top             =   255
            Width           =   2490
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   11175
         Style           =   1  'Graphical
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1200
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   11175
         Style           =   1  'Graphical
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   855
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   11175
         Style           =   1  'Graphical
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   510
         Width           =   375
      End
      Begin VB.CommandButton cmdCusRef 
         Caption         =   "..."
         Height          =   315
         Left            =   3880
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CommandButton cmdReq 
         Caption         =   "..."
         Height          =   315
         Left            =   6720
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CommandButton cmdReqDoc 
         Caption         =   "เลือกรายการ"
         Height          =   315
         Left            =   7110
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   150
         Width           =   1185
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   2745
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   510
         Width           =   375
      End
      Begin VB.ComboBox cboBank 
         Height          =   315
         Left            =   2080
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   855
         Width           =   4410
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   450
         Left            =   60
         TabIndex        =   1
         Top             =   6180
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   80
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
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   80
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
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   80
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
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   80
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
         Begin VB.Label lblCreateUser 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   9
            Top             =   140
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2640
            TabIndex        =   8
            Top             =   140
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8340
            TabIndex        =   7
            Top             =   140
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5520
            TabIndex        =   6
            Top             =   140
            Width           =   675
         End
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3150
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   510
         Width           =   3315
         _ExtentX        =   5847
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   2085
         TabIndex        =   13
         Top             =   510
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   5400
         TabIndex        =   18
         Top             =   150
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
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
      Begin EMS.SmartTextBox txtAvailableAmount 
         Height          =   315
         Left            =   9945
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   150
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtCustomerRef 
         Height          =   315
         Left            =   2085
         TabIndex        =   32
         Top             =   150
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtFileName 
         Height          =   315
         Left            =   2085
         TabIndex        =   33
         Top             =   1200
         Width           =   4365
         _ExtentX        =   7699
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   10050
         TabIndex        =   36
         Top             =   510
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   10050
         TabIndex        =   39
         Top             =   855
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   10050
         TabIndex        =   42
         Top             =   1200
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.ComboSelect cboMaker 
         Height          =   315
         Left            =   2085
         TabIndex        =   44
         Top             =   1545
         Width           =   4395
         _ExtentX        =   7752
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
         RoleName        =   "ชื่อผู้จัดทำ"
      End
      Begin EMS.SmartTextBox txtMakerPos 
         Height          =   315
         Left            =   8025
         TabIndex        =   47
         Top             =   1545
         Width           =   3525
         _ExtentX        =   6218
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.ComboSelect cboAuthorize 
         Height          =   315
         Left            =   2085
         TabIndex        =   49
         Top             =   1890
         Width           =   4395
         _ExtentX        =   7752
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
         RoleName        =   "ชื่อผู้จัดทำ"
      End
      Begin EMS.SmartTextBox txtAuthrizePos 
         Height          =   315
         Left            =   8025
         TabIndex        =   50
         Top             =   1890
         Width           =   3525
         _ExtentX        =   6218
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin GridEX20.GridEX grdData 
         Height          =   1695
         Left            =   90
         TabIndex        =   66
         Top             =   2850
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   2990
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS312.frx":0000
         FormatStyle(2)  =   "frmACCS312.frx":015C
         FormatStyle(3)  =   "frmACCS312.frx":020C
         FormatStyle(4)  =   "frmACCS312.frx":02C0
         FormatStyle(5)  =   "frmACCS312.frx":0398
         FormatStyle(6)  =   "frmACCS312.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS312.frx":0530
      End
      Begin EMS.SmartTextBox txtTotal 
         Height          =   315
         Left            =   9615
         TabIndex        =   67
         TabStop         =   0   'False
         Top             =   4575
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   556
         Alignment       =   1
         NoChange        =   -1  'True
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
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9210
         TabIndex        =   68
         Top             =   4635
         Width           =   285
      End
      Begin VB.Label lblAuthorizeName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้อนุมัติ (Authorize)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   510
         TabIndex        =   52
         Top             =   1950
         Width           =   1515
      End
      Begin VB.Label lblAuthorizePos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6825
         TabIndex        =   51
         Top             =   1950
         Width           =   1125
      End
      Begin VB.Label lblMakerPos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6870
         TabIndex        =   48
         Top             =   1605
         Width           =   1080
      End
      Begin VB.Label lblMakerName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้จัดทำ (Maker)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   765
         TabIndex        =   45
         Top             =   1605
         Width           =   1260
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เงินเข้าบัญชีผู้รับ (Effective Date)"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   7335
         TabIndex        =   43
         Top             =   1260
         Width           =   2625
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่โอนเงิน (Debit Date)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   8190
         TabIndex        =   40
         Top             =   915
         Width           =   1770
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ (Reference Date)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   7995
         TabIndex        =   37
         Top             =   570
         Width           =   1965
      End
      Begin VB.Label lblFileName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อไฟล์ (Filename)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   765
         TabIndex        =   34
         Top             =   1260
         Width           =   1260
      End
      Begin VB.Label lblCusRef 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่อ้างอิง (Customer Ref.)"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   210
         Width           =   1905
      End
      Begin VB.Label lblReqNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ฎีกา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4680
         TabIndex        =   21
         Top             =   210
         Width           =   645
      End
      Begin VB.Label lblAvailableAmount 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ยอดคงเหลือของฎีกา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8475
         TabIndex        =   20
         Top             =   210
         Width           =   1380
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1335
         TabIndex        =   15
         Top             =   570
         Width           =   690
      End
      Begin VB.Label lblBank 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "โอนไปยังธนาคาร"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   810
         TabIndex        =   14
         Top             =   915
         Width           =   1215
      End
   End
   Begin MSComDlg.CommonDialog cmdImportFromCsv 
      Left            =   8580
      Top             =   6840
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   5420
      TabIndex        =   23
      Top             =   6720
      Width           =   1900
   End
End
Attribute VB_Name = "frmACCS312"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS312"
Private Const SCREEN_ID As String = "ACCS312"
Private Const TITLE_NAME As String = "บันทึกโอนเงิน"
Private Const REC_AC_NO_LENGTH As Long = 10
Private Const REC_AC_NO_LENGTH_GSB As Long = 12

Private Const CA_REFER_DATE As Integer = 0
Private Const CA_DEBIT_DATE As Integer = 1
Private Const CA_EFF_DATE As Integer = 2
Private Const CA_SAPR3_DATE As Integer = 3

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mClsOrg As clsOrg
Private mClsTmpOrg As clsOrg
Private mArrayBank As CgrdArray
Private mCArrayJournal As CgrdArray
Private mClsJournal As clsAccJournal
Private iMode As Enum_ScrMode
Private iDetailMode As Enum_ScrMode

Private mCustomerRef As String
Private mOldCustomerRef As String
Private mOnlineId As String
Private mOrgId As String

Private mReqID As String
Private mReqDate As String
Private mReqPerID As String
Private mSupplierID As String
Private mRecBookBankID As String
Private mRequestOrTax As String
Private mEstimateFlag As String
Private mBankID As String
Private mBookBankId As String
Private mTotTransAmt As Double
Private mOldTotTransAmt As Double
Private mPVType As String
Private mSelectReqDoc As Boolean

Private mCArrayReqDoc As CgrdArray

Private Enum GCOL
   C_COL_SEQ = 0
   C_ONLINE_D_ID
   C_ACCOUNT_NO
   C_RECEIVER_NAME
   C_REFERENCE_NO
   C_TRANS_AMT
   C_REC_BOOK_BANK_ID
   C_PV_ESTIMATE_FLAG
   C_REQ_PER_ID
   C_BANK_ID
   C_BOOK_BANK_NO_MAX_UNIT
   C_COUNT
End Enum

Private Enum GCOL_IMPORT
   C_ACCOUNT_NO
   C_RECEIVER_NAME
   C_TRANS_AMT
   C_REFERENCE_NO
   C_COL_SEQ
   C_ONLINE_D_ID
   C_REC_BOOK_BANK_ID
   C_PV_ESTIMATE_FLAG
   C_REQ_PER_ID
   C_COUNT
End Enum

Private Enum GCOL_JR
   C_JR_JOURNAL_DESC
   C_JR_EF_TYPE
   C_JR_BUDGET_YEAR
   C_JR_ACC_ID
   C_JR_JR_FLAG
   C_JR_JR_AMT
   C_JR_COUNT
End Enum

Private Enum GCOL_REF_REQ
   C_REQ_ID
   C_REQ_NO
   C_REQ_DATE
   C_REMAIN_AMT
   C_PV_TYPE
   C_REF_REQ_COUNT
End Enum

Private Enum GCOL_REQ_DOC
   C_REQ_PER_ID
   C_REQ_NAME
   C_ACCOUNT_NO
   C_REQ_AMT
   C_REQUEST
   C_SUPPLIER_ID
   C_REC_BOOK_BANK_ID
   C_PV_ESTIMATE_FLAG
   C_BANK_ID
   C_BOOK_BANK_NO_MAX_UNIT
   C_COUNT
End Enum

Public Property Set SetCArrayReqDoc(value As CgrdArray)
   Set mCArrayReqDoc = value
End Property

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If Not (obj.name = txtOrgName.name Or obj.name = mskOrgCode.name Or obj.name = txtCustomerRef.name) Then
         Call ClearControlData(obj)
      End If
   Next obj

   If iMode = Add Then txtCustomerRef.Text = ""

   mOnlineId = ""
   mBankID = ""
   mBookBankId = ""
   mReqID = ""
   mReqDate = ""
   mReqPerID = ""
   mSupplierID = ""
   mRecBookBankID = ""
   mTotTransAmt = 0
   mOldTotTransAmt = 0
   mPVType = ""
   mSelectReqDoc = False
   mCArrayReqDoc.Clear
   
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearFieldDtl()
On Error GoTo ErrHandle

'  mskRecAcNo.Text = gConstAccount
'  mskRecAcNo.Mask = gConstAccountFormat
  mskRecAcNo.Text = ""
  mskRecAcNo.Mask = ""
  txtAccountName.Text = ""
  txtDetail.Text = ""
  txtTransAmt.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldDtl")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldDtl", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEX.Rebind

   Call SetDataDetail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   Dim i As Integer
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If

      If TypeOf obj Is CheckBox Then
         obj.Enabled = pFlag
      End If

      If TypeOf obj Is ComboBox Then
         obj.Enabled = pFlag
      End If

      If TypeOf obj Is ComboSelect Then
         obj.Enabled = pFlag
      End If
   Next

   For i = 0 To cmdDate.count - 1
      mskDate(i).Enabled = pFlag
      cmdDate(i).Enabled = pFlag
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   Dim i As Integer

   Index = 0
   txtCustomerRef.tabIndex = Index
   Index = Index + 1
   cmdCusRef.tabIndex = Index
   Index = Index + 1
   txtReqNo.tabIndex = Index
   Index = Index + 1
   cmdReq.tabIndex = Index
   Index = Index + 1
   cmdReqDoc.tabIndex = Index

   Index = Index + 1
   mskDate(CA_REFER_DATE).tabIndex = Index
   Index = Index + 1
   cboBank.tabIndex = Index
   Index = Index + 1
   mskDate(CA_DEBIT_DATE).tabIndex = Index
   Index = Index + 1
   txtFileName.tabIndex = Index
   Index = Index + 1
   mskDate(CA_EFF_DATE).tabIndex = Index
   Index = Index + 1
   cboMaker.tabIndex = Index
   Index = Index + 1
   txtMakerPos.tabIndex = Index
   Index = Index + 1
   cboAuthorize.tabIndex = Index
   Index = Index + 1
   txtAuthrizePos.tabIndex = Index
   Index = Index + 1
   txtSAPR3.tabIndex = Index
   Index = Index + 1
   mskDate(CA_SAPR3_DATE).tabIndex = Index
   Index = Index + 1
   mskRecAcNo.tabIndex = Index
   Index = Index + 1
   txtTransAmt.tabIndex = Index
   Index = Index + 1
   txtAccountName.tabIndex = Index
   Index = Index + 1
   txtDetail.tabIndex = Index
   Index = Index + 1
   cmdImport.tabIndex = Index
   Index = Index + 1
   cmdAddDetail.tabIndex = Index
   Index = Index + 1
   cmdEditDetail.tabIndex = Index
   Index = Index + 1
   cmdDeleteDetail.tabIndex = Index
   Index = Index + 1
   cmdSaveDetail.tabIndex = Index
   Index = Index + 1
   cmdCancelDetail.tabIndex = Index

   Index = Index + 1
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdDetail.tabIndex = Index
   Index = Index + 1
   cmdDownload.tabIndex = Index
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, pColVisible:=False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีผู้รับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้รับ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่โอน", 3, jgexAlignRight)
   
   m_TotalWidth = 16
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   Dim i As Integer

   i = 0
   Call SetSmartTextBoxProperty(txtCustomerRef, i, , , txtCustomerRef.maxLength)
   Call SetCtrlProperty(cmdCusRef, i)
   Call SetSmartTextBoxProperty(txtReqNo, i, , , 10)
   Call SetCtrlProperty(cmdReq, i)
   Call SetCtrlProperty(cmdReqDoc, i)
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdOrg, i)
   Call SetCtrlProperty(mskDate(CA_REFER_DATE), i)
   Call SetCtrlProperty(cmdDate(CA_REFER_DATE), i)
   Call LoadCboBank(cboBank, mArrayBank, False)
   Call SetCtrlProperty(mskDate(CA_DEBIT_DATE), i)
   Call SetCtrlProperty(cmdDate(CA_DEBIT_DATE), i)
   Call SetSmartTextBoxProperty(txtFileName, i, , , 100)
   Call SetCtrlProperty(mskDate(CA_EFF_DATE), i)
   Call SetCtrlProperty(cmdDate(CA_EFF_DATE), i)
   Call SetCtrlProperty(cboMaker, i)
   Call SetSmartTextBoxProperty(txtMakerPos, i, , , 100)
   Call SetCtrlProperty(cboAuthorize, i)
   Call SetSmartTextBoxProperty(txtAuthrizePos, i, , , 100)
   Call SetSmartTextBoxProperty(txtSAPR3, i, , , 10)
   Call SetCtrlProperty(mskDate(CA_SAPR3_DATE), i)
   Call SetCtrlProperty(cmdDate(CA_SAPR3_DATE), i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(mskRecAcNo, i)
   Call SetSmartTextBoxProperty(txtTransAmt, i, , eCurrency, 20)
   Call SetSmartTextBoxProperty(txtAccountName, i, , , 100)
   Call SetSmartTextBoxProperty(txtDetail, i, , , 100)

  Call SetCtrlProperty(cmdImport, i)
  Call SetCtrlProperty(cmdAddDetail, i)
  Call SetCtrlProperty(cmdEditDetail, i)
  Call SetCtrlProperty(cmdDeleteDetail, i)
  Call SetCtrlProperty(cmdSaveDetail, i)
  Call SetCtrlProperty(cmdCancelDetail, i)

  Call SetCtrlProperty(cmdAdd, i)
  Call SetCtrlProperty(cmdEdit, i)
  Call SetCtrlProperty(cmdDelete, i)
  Call SetCtrlProperty(cmdSave, i)
  Call SetCtrlProperty(cmdCancel, i)
  Call SetCtrlProperty(cmdExit, i)

   mskOrgCode.tag = gUser.ORG_ID
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME

   mOrgId = mskOrgCode.tag
   Call SetClsTmpOrg(gUser.ORG_ID, Format_Org(gUser.ORG_FULLCODE), gUser.ORG_NAME, gUser.ORG_CENTER)

   If Not gUser.IsOrgCenter Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If

   mskOrgCode.Enabled = False
   cmdOrg.Enabled = False
   txtOrgName.Enabled = False
   
'   mskRecAcNo.Text = gConstAccount
'   mskRecAcNo.Mask = gConstAccountFormat
   mskRecAcNo.Text = ""
   mskRecAcNo.Mask = ""

   'Combo Maker / Authorize
   cboMaker.Clone = gCboOfficer
   cboMaker.LockLevel = cbsOffice
   cboAuthorize.Clone = gCboOfficer
   cboAuthorize.LockLevel = cbsOffice

   cmdDate(CA_REFER_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CA_DEBIT_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CA_EFF_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CA_SAPR3_DATE).Picture = LoadResPicture("CALENDAR", 0)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub cboAuthorize_Change()
On Error GoTo ErrHandle

   txtAuthrizePos.Text = cboAuthorize.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuthorize_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAuthorize_Click()
On Error GoTo ErrHandle

   txtAuthrizePos.Text = cboAuthorize.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuthorize_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMaker_Change()
On Error GoTo ErrHandle

   txtMakerPos.Text = cboMaker.Text2
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMaker_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMaker_Click()
On Error GoTo ErrHandle

   txtMakerPos.Text = cboMaker.Text2
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMaker_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Call SetLocalMode(mode:=Add)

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
   If Not mLock.LockUI Then Exit Sub

   If Not ValidateReqNo Then GoTo BEFORE_EXIT

   iDetailMode = Add
   Call SetDtlLocalMode(mode:=iDetailMode)
   Call ClearFieldDtl

   If mskRecAcNo.Enabled And mskRecAcNo.Visible Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      mskRecAcNo.SetFocus
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   If iMode = Add Then
      txtCustomerRef.Text = ""
      mCustomerRef = ""
      mOldCustomerRef = ""
      Call SetLocalMode(mode:=Initial)
   Else
      txtCustomerRef.Text = mCustomerRef
      If Not GetBankOnline Then GoTo BEFORE_EXIT

      Call SetLocalMode(mode:=Ready)
      If txtCustomerRef.Enabled And txtCustomerRef.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtCustomerRef.SetFocus
      End If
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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Call SetDataDetail
   mCGridEX.Rebind
   grdData.Row = mCArray.ItemCount

   iDetailMode = Ready
   Call SetDtlLocalMode(mode:=iDetailMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCusRef_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   
   Call SearchData(mLock)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCusRef_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Call ClickCalendar(mskDate(Index))
   If mskDate(Index).Enabled Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      mskDate(Index).SetFocus
   End If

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

   If Not mLock.LockUI Then Exit Sub

   If MsgBox(GetMsg(Delete_Data_Confirm, "การโอนเงิน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   Call SetLocalMode(mode:=Initial)
   txtCustomerRef.Text = ""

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
   If Not mLock.LockUI Then Exit Sub
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการผู้รับเงิน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   Dim i As Integer

   mCArray.Remove (grdData.Row)
   If mCArray.ItemCount = 0 Then Call ClearGrid
   
     For i = 0 To mCArray.ItemCount
      mCArray(i, GCOL.C_COL_SEQ) = i
   Next i
   
   mCGridEX.Rebind

   iDetailMode = Ready
   Call SetDtlLocalMode(mode:=iDetailMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCL06
   Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then Exit Sub

   Set frm = New frmACCL06
   Load frm
   frm.Show vbModal

   If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = mskOrgCode.tag
         frm2.P_ORG_CENTER = mClsTmpOrg.ORG_CENTER
         frm2.P_DOC_TYPE = "A304"
         frm2.P_DOC_ID = mOnlineId
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDownload_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Dim mSmtis As clsSmtis
   Dim frm As frmACCS312_1
   Dim fName As String
   Dim fPath As String
   Set frm = New frmACCS312_1
   
   Set mSmtis = New clsSmtis
   
   frm.ENABLE_CHKBOX = False
   frm.fromSCREEN = SCREEN_ID
   Load frm
   frm.Show vbModal
   If Not frm.isConFirm Then GoTo BEFORE_EXIT
   If Not frm.isChkBox Then GoTo BEFORE_EXIT
   
   fPath = Mid$(frm.FileName, 1, InStrRev(frm.FileName, "\"))
   fName = Mid$(frm.FileName, InStrRev(frm.FileName, "\") + 1)

   If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Template) Then
      If Not mSmtis.RecvFile(frmGhost.SmarTISc1, fPath, fName, gTemplateFileIdBankOnline) Then GoTo BEFORE_EXIT
      Call MsgBox(GetMsg(Export_Complete), vbInformation)
      Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   End If
   
BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDownload_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Call SetLocalMode(mode:=edit)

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
   If Not mLock.LockUI Then Exit Sub

   Dim strAccountNo As String

   If Not ValidateDetailData Then GoTo BEFORE_EXIT
   If Not ValidateBookBankNo(mode:=edit) Then GoTo BEFORE_EXIT

   strAccountNo = Unformat_BookBankNo(mskRecAcNo.Text)

'   mCArray(grdData.Row, GCOL.C_ACCOUNT_NO) = mskRecAcNo.Text
   mCArray(grdData.Row, GCOL.C_ACCOUNT_NO) = IIf(strAccountNo = "", "", Format_BookBankNo(strAccountNo))
   mCArray(grdData.Row, GCOL.C_RECEIVER_NAME) = txtAccountName.Text
   mCArray(grdData.Row, GCOL.C_TRANS_AMT) = Format_Number(txtTransAmt.Text)
   mCArray(grdData.Row, GCOL.C_REFERENCE_NO) = txtDetail.Text

   mCGridEX.RefreshRowIndex (grdData.Row)

   Call SetDataDetail

   iDetailMode = Ready
   Call SetDtlLocalMode(mode:=iDetailMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReq_Click()
On Error GoTo ErrHandle
Dim i As Integer
   If Not mLock.LockUI Then Exit Sub

   Dim frm As frmACCS302s
      
   Set frm = New frmACCS302s
   frm.P_REQ_TYPE = REQUEST_TYPE_2
   frm.P_STATUS = REQUEST_STATUS_Y
   frm.P_SRH_OPTION = "B"
   frm.Show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT

   Call ClearReqNo

   txtReqNo.Text = frm.gREQ_NO
   mReqID = frm.gREQ_ID
   mPVType = frm.gPV_TYPE
   mReqDate = ThaiDate(frm.gDOC_DATE)
   
   Call cmdReqDoc_Enabled

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReqDoc_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS306_1
   Dim pData() As String
   Dim i As Integer
   Dim strAccountNo As String

   Set frm = New frmACCS306_1
   frm.P_REQ_ID = mReqID
   frm.P_REQ_NO = txtReqNo.Text
   frm.P_SRH_OPTION = "B"
   frm.P_PV_TYPE = mPVType
   frm.Show vbModal

   If Not frm.P_SELECTED Then GoTo BEFORE_EXIT

   Call ClearReqDoc

   mSelectReqDoc = True

   ReDim pData(GCOL_REQ_DOC.C_COUNT) As String
   Call CloneCGridArray(frm.P_CARRAY_REQ_DOC, mCArrayReqDoc)
'   For i = 1 To frm.P_CARRAY_REQ_DOC.ItemCount
'      pData(GCOL_REQ_DOC.C_REQ_PER_ID) = frm.P_CARRAY_REQ_DOC.data(i, GCOL_REQ_DOC.C_REQ_PER_ID)
'      pData(GCOL_REQ_DOC.C_REQ_NAME) = frm.P_CARRAY_REQ_DOC.data(i, GCOL_REQ_DOC.C_REQ_NAME)
'      pData(GCOL_REQ_DOC.C_ACCOUNT_NO) = frm.P_CARRAY_REQ_DOC.data(i, GCOL_REQ_DOC.C_ACCOUNT_NO)
'      pData(GCOL_REQ_DOC.C_REQ_AMT) = frm.P_CARRAY_REQ_DOC.data(i, GCOL_REQ_DOC.C_REQ_AMT)
'      pData(GCOL_REQ_DOC.C_REQUEST) = frm.P_CARRAY_REQ_DOC.data(i, GCOL_REQ_DOC.C_REQUEST)
'      pData(GCOL_REQ_DOC.C_SUPPLIER_ID) = frm.P_CARRAY_REQ_DOC.data(i, GCOL_REQ_DOC.C_SUPPLIER_ID)
'      pData(GCOL_REQ_DOC.C_REC_BOOK_BANK_ID) = frm.P_CARRAY_REQ_DOC.data(i, GCOL_REQ_DOC.C_REC_BOOK_BANK_ID)
'      pData(GCOL_REQ_DOC.C_PV_ESTIMATE_FLAG) = frm.P_CARRAY_REQ_DOC.data(i, GCOL_REQ_DOC.C_PV_ESTIMATE_FLAG)
'
'      If Not mCArrayReqDoc.Add(pData) Then GoTo BEFORE_EXIT
'   Next i

   ReDim pData(GCOL.C_COUNT) As String
   For i = 1 To mCArrayReqDoc.ItemCount
      mReqPerID = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQ_PER_ID)
      mRequestOrTax = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQUEST)
      mRecBookBankID = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REC_BOOK_BANK_ID)

      mEstimateFlag = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_PV_ESTIMATE_FLAG)
      mSupplierID = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_SUPPLIER_ID)

      If (mRecBookBankID <> "" Or mEstimateFlag = "Y") Then
         strAccountNo = Unformat_BookBankNo(mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_ACCOUNT_NO))

         pData(GCOL.C_COL_SEQ) = i
'         pData(GCOL.C_ACCOUNT_NO) = IIf(Unformat_BookBankNo(mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_ACCOUNT_NO)) = "", gConstAccount, Format_BookBankNo(mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_ACCOUNT_NO)))
         pData(GCOL.C_ACCOUNT_NO) = IIf(strAccountNo = "", "", Format_BookBankNo(strAccountNo))
         pData(GCOL.C_RECEIVER_NAME) = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQ_NAME)
         pData(GCOL.C_REFERENCE_NO) = ""
         pData(GCOL.C_TRANS_AMT) = Format_Number(mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQ_AMT))
         pData(GCOL.C_REC_BOOK_BANK_ID) = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REC_BOOK_BANK_ID)
         pData(GCOL.C_PV_ESTIMATE_FLAG) = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_PV_ESTIMATE_FLAG)
         pData(GCOL.C_REQ_PER_ID) = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQ_PER_ID)
         pData(GCOL.C_BANK_ID) = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_BANK_ID)
         pData(GCOL.C_BOOK_BANK_NO_MAX_UNIT) = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_BOOK_BANK_NO_MAX_UNIT)

         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT

         iDetailMode = Ready
         mCGridEX.Rebind
      End If

      If (mSupplierID <> "" Or mRecBookBankID = "") And mEstimateFlag <> "Y" Then
         strAccountNo = Unformat_BookBankNo(mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_ACCOUNT_NO))
      
'         mskRecAcNo.Text = IIf(Unformat_BookBankNo(mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_ACCOUNT_NO)) = "", gConstAccount, Format_BookBankNo(mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_ACCOUNT_NO)))
         mskRecAcNo.Text = IIf(strAccountNo = "", "", Format_BookBankNo(strAccountNo))
         txtTransAmt.Text = Format_Number(mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQ_AMT))
         txtAccountName.Text = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQ_NAME)

         iDetailMode = Add
         Call SetDtlLocalMode(mode:=iDetailMode)
      End If
   Next i

   txtAvailableAmount.Text = Format_Number(frm.P_SELECTED_REQ_AMT)

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdReqDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   If Not ValidateData Then GoTo BEFORE_EXIT

   If Not LookUpAccJournal Then GoTo BEFORE_EXIT

   If Not SaveData Then GoTo BEFORE_EXIT

   If Not GetBankOnline Then GoTo BEFORE_EXIT
   
   Call SetLocalMode(mode:=Ready)
   If txtCustomerRef.Enabled And txtCustomerRef.Visible Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      txtCustomerRef.SetFocus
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

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Dim i As Integer
   Dim pData(GCOL.C_COUNT) As String
   Dim strAccountNo As String

   If Not ValidateDetailData Then GoTo BEFORE_EXIT
   If Not ValidateBookBankNo(mode:=Add) Then GoTo BEFORE_EXIT

   If mPVType = "2" And mCArrayReqDoc.ItemCount > 1 Then
      For i = 1 To mCArrayReqDoc.ItemCount
         If mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REC_BOOK_BANK_ID) = "" Then
            mReqPerID = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQ_PER_ID)
            Exit For
         End If
      Next i
   End If

   strAccountNo = Unformat_BookBankNo(mskRecAcNo.Text)

   pData(GCOL.C_COL_SEQ) = mCArray.ItemCount + 1
'   pData(GCOL.C_ACCOUNT_NO) = mskRecAcNo.Text
   pData(GCOL.C_ACCOUNT_NO) = IIf(strAccountNo = "", "", Format_BookBankNo(strAccountNo))
   pData(GCOL.C_RECEIVER_NAME) = txtAccountName.Text
   pData(GCOL.C_REFERENCE_NO) = txtDetail.Text
   pData(GCOL.C_TRANS_AMT) = Format_Number(txtTransAmt.Text)
   pData(GCOL.C_REQ_PER_ID) = mReqPerID

   If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
   mCGridEX.Rebind

   Call ClearFieldDtl

   If mskRecAcNo.Enabled And mskRecAcNo.Visible Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      mskRecAcNo.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Call SearchData(mLock)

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS312 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then Exit Sub

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg
   Set mClsTmpOrg = New clsOrg

   Me.tag = SCREEN_ID

   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdCusRef.tag = "SEARCH"

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetProperty
   Call SetTabIndex
   
   Set mCArrayReqDoc = New CgrdArray
   Call mCArrayReqDoc.Init(GCOL_REQ_DOC.C_COUNT)

   Call SetControl(False)

   Call SetLocalMode(mode:=Initial)
   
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

Private Sub SetLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode = mode
   Call SetMode(Me, iMode)

   Dim obj As control
   Dim i As Integer
   
   cmdDetail.Visible = False
   cmdDetail.Enabled = False

   Select Case mode
      Case Initial
         Call ClearField

         txtCustomerRef.Locked = False
         txtCustomerRef.TabStop = True
         cmdCusRef.Enabled = True
         cmdCusRef.TabStop = True

         txtReqNo.Locked = True
         txtReqNo.TabStop = False
         cmdReq.Enabled = False
         Call cmdReqDoc_Enabled

         txtCustomerRef.Locked = False
         txtCustomerRef.TabStop = True
         cmdCusRef.Enabled = True
         cmdCusRef.TabStop = True
         txtReqNo.Locked = True
         txtReqNo.TabStop = False
         cmdReq.Enabled = False
         Call cmdReqDoc_Enabled

         mskDate(CA_REFER_DATE).Enabled = False
         cmdDate(CA_REFER_DATE).Enabled = False
         cboBank.Enabled = False
         mskDate(CA_DEBIT_DATE).Enabled = False
         cmdDate(CA_DEBIT_DATE).Enabled = False
         txtFileName.Locked = True
         mskDate(CA_EFF_DATE).Enabled = False
         cmdDate(CA_EFF_DATE).Enabled = False
         cboMaker.Enabled = False
         txtMakerPos.Locked = True
         cboAuthorize.Enabled = False
         txtAuthrizePos.Locked = True

         txtSAPR3.Locked = True
         mskDate(CA_SAPR3_DATE).Enabled = False
         cmdDate(CA_SAPR3_DATE).Enabled = False

         If gUser.ORG_ID <> mskOrgCode.tag Then
            mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
            mskOrgCode.tag = gUser.ORG_ID
            txtOrgName.Text = gUser.ORG_NAME

            mOrgId = mskOrgCode.tag

            Call SetClsTmpOrg(gUser.ORG_ID, Format_Org(gUser.ORG_FULLCODE), gUser.ORG_NAME, gUser.ORG_CENTER)
         End If
         
         iDetailMode = Initial
         Call SetDtlLocalMode(mode:=iDetailMode)

      Case Ready
         txtCustomerRef.Locked = False
         txtCustomerRef.TabStop = True
         cmdCusRef.Enabled = True
         cmdCusRef.TabStop = True
         txtReqNo.Locked = True
         txtReqNo.TabStop = False
         cmdReq.Enabled = False
         Call cmdReqDoc_Enabled

         mskDate(CA_REFER_DATE).Enabled = False
         cmdDate(CA_REFER_DATE).Enabled = False
         cboBank.Enabled = False
         mskDate(CA_DEBIT_DATE).Enabled = False
         cmdDate(CA_DEBIT_DATE).Enabled = False
         txtFileName.Locked = True
         mskDate(CA_EFF_DATE).Enabled = False
         cmdDate(CA_EFF_DATE).Enabled = False
         cboMaker.Enabled = False
         txtMakerPos.Locked = True
         cboAuthorize.Enabled = False
         txtAuthrizePos.Locked = True

         txtSAPR3.Locked = True
         mskDate(CA_SAPR3_DATE).Enabled = False
         cmdDate(CA_SAPR3_DATE).Enabled = False

         cmdDetail.Visible = True
         cmdDetail.Enabled = True

         If gUser.ORG_ID <> mskOrgCode.tag Then
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         End If

         iDetailMode = Initial
         Call SetDtlLocalMode(mode:=Initial)

      Case Add
         Call ClearField

         txtCustomerRef.Locked = False
         txtCustomerRef.TabStop = True
         cmdCusRef.Enabled = False
         cmdCusRef.TabStop = False
         
         txtReqNo.Locked = False
         txtReqNo.TabStop = True
         cmdReq.Enabled = True
         Call cmdReqDoc_Enabled

         mskDate(CA_REFER_DATE).Enabled = True
         cmdDate(CA_REFER_DATE).Enabled = True
         cboBank.Enabled = True
         mskDate(CA_DEBIT_DATE).Enabled = True
         cmdDate(CA_DEBIT_DATE).Enabled = True
         txtFileName.Locked = False
         mskDate(CA_EFF_DATE).Enabled = True
         cmdDate(CA_EFF_DATE).Enabled = True
         cboMaker.Enabled = True
         txtMakerPos.Locked = False
         cboAuthorize.Enabled = True
         txtAuthrizePos.Locked = False

         txtSAPR3.Locked = False
         mskDate(CA_SAPR3_DATE).Enabled = True
         cmdDate(CA_SAPR3_DATE).Enabled = True

         iDetailMode = Ready
         Call SetDtlLocalMode(mode:=Ready)

         If gUser.ORG_ID <> mskOrgCode.tag Then
            mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
            mskOrgCode.tag = gUser.ORG_ID
            txtOrgName.Text = gUser.ORG_NAME

            mOrgId = mskOrgCode.tag
            Call SetClsTmpOrg(gUser.ORG_ID, Format_Org(gUser.ORG_FULLCODE), gUser.ORG_NAME, gUser.ORG_CENTER)
         End If

   Case edit
         txtCustomerRef.Locked = False
         txtCustomerRef.TabStop = True
         cmdCusRef.Enabled = False
         cmdCusRef.TabStop = False
         
         txtReqNo.Locked = True
         txtReqNo.TabStop = False
         cmdReq.Enabled = False
         Call cmdReqDoc_Enabled

         mskDate(CA_REFER_DATE).Enabled = True
         cmdDate(CA_REFER_DATE).Enabled = True
         cboBank.Enabled = True
         mskDate(CA_DEBIT_DATE).Enabled = True
         cmdDate(CA_DEBIT_DATE).Enabled = True
         txtFileName.Locked = False
         mskDate(CA_EFF_DATE).Enabled = True
         cmdDate(CA_EFF_DATE).Enabled = True
         cboMaker.Enabled = True
         txtMakerPos.Locked = False
         cboAuthorize.Enabled = True
         txtAuthrizePos.Locked = False

         mskDate(CA_SAPR3_DATE).Enabled = True
         cmdDate(CA_SAPR3_DATE).Enabled = True
         txtSAPR3.Locked = False

         iDetailMode = Ready
         Call SetDtlLocalMode(mode:=Ready)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDtlLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Call SetButtonDetail(mode)

   Select Case mode
      Case Initial
         mskRecAcNo.Enabled = False
         mskRecAcNo.TabStop = False
         txtTransAmt.Locked = True
         txtTransAmt.TabStop = False
         txtAccountName.Locked = True
         txtAccountName.TabStop = False
         txtDetail.Locked = True
         txtDetail.TabStop = False

      Case Ready
         If grdData.Rowcount > 0 Then
            mskRecAcNo.Enabled = True And mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) = ""
            mskRecAcNo.TabStop = True And mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) = ""
            txtTransAmt.Locked = False Or (mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) <> "" Or mCArray(grdData.Row, GCOL.C_PV_ESTIMATE_FLAG) = "Y")
            txtTransAmt.TabStop = True And mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) = "" And mCArray(grdData.Row, GCOL.C_PV_ESTIMATE_FLAG) <> "Y"
            txtAccountName.Locked = False Or mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) <> ""
            txtAccountName.TabStop = True And mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) = ""

            txtDetail.Locked = False
            txtDetail.TabStop = True
         Else
            mskRecAcNo.Enabled = False
            mskRecAcNo.TabStop = False
            txtTransAmt.Locked = True
            txtTransAmt.TabStop = False
            txtAccountName.Locked = True
            txtAccountName.TabStop = False
            txtDetail.Locked = True
            txtDetail.TabStop = False
         End If

      Case Add
         mskRecAcNo.Enabled = True
         mskRecAcNo.TabStop = True
         txtTransAmt.Locked = False
         txtTransAmt.TabStop = True
         txtAccountName.Locked = False
         txtAccountName.TabStop = True
         txtDetail.Locked = False
         txtDetail.TabStop = True
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDtlLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonDetail(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case Initial
         cmdImport.Visible = True
         cmdImport.Enabled = False
         cmdAddDetail.Visible = True
         cmdAddDetail.Enabled = False

         cmdEditDetail.Visible = True
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = True
         cmdDeleteDetail.Enabled = False
         cmdSaveDetail.Visible = False
         cmdSaveDetail.Enabled = False
         cmdCancelDetail.Visible = False
         cmdCancelDetail.Enabled = False

      Case Ready
         cmdImport.Visible = True
         cmdImport.Enabled = True
         cmdAddDetail.Visible = True
         cmdAddDetail.Enabled = True

         If grdData.Rowcount > 0 Then
            cmdImport.Enabled = True And mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) = "" And mCArray(grdData.Row, GCOL.C_PV_ESTIMATE_FLAG) <> "Y"
            cmdAddDetail.Enabled = True And mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) = "" And mCArray(grdData.Row, GCOL.C_PV_ESTIMATE_FLAG) <> "Y"
            cmdEditDetail.Visible = True
            cmdEditDetail.Enabled = True
            cmdDeleteDetail.Visible = True
            cmdDeleteDetail.Enabled = True And mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID) = "" And mCArray(grdData.Row, GCOL.C_PV_ESTIMATE_FLAG) <> "Y"
         Else
            cmdEditDetail.Visible = True
            cmdEditDetail.Enabled = False
            cmdDeleteDetail.Visible = True
            cmdDeleteDetail.Enabled = False
         End If
         
         cmdSaveDetail.Visible = False
         cmdSaveDetail.Enabled = False
         cmdCancelDetail.Visible = False
         cmdCancelDetail.Enabled = False
 
         grdData.Enabled = True
         
      Case Add
         cmdImport.Visible = True
         cmdImport.Enabled = False
         cmdAddDetail.Visible = True
         cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False
         cmdDeleteDetail.Enabled = False
         cmdSaveDetail.Visible = True
         cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True
         cmdCancelDetail.Enabled = True

         grdData.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButtonDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   
   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mClsOrg) Then
      GoTo BEFORE_EXIT
   End If

   mOrgId = mskOrgCode.tag

   Call SetClsTmpOrg(mClsOrg.ORG_ID, mClsOrg.ORG_FULLCODE, mClsOrg.ORG_NAME, mClsOrg.ORG_CENTER)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call SetDataDetail
   If grdData.Rowcount > 0 And (iMode = Add Or iMode = edit) Then
      Call SetDtlLocalMode(iDetailMode)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   Set mClsOrg = New clsOrg
   If Not GetOrg_Acc(mClsOrg, mskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.Text = mClsOrg.ORG_NAME
   mOrgId = mskOrgCode.tag

   Call SetClsTmpOrg(mClsOrg.ORG_ID, mClsOrg.ORG_FULLCODE, mClsOrg.ORG_NAME, mClsOrg.ORG_CENTER)

   Call ChkOrg

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkOrg()
On Error GoTo ErrHandle
   
   If mClsOrg.ORG_ID <> gUser.ORG_ID Then
      cmdAdd.Enabled = False
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkOrg")
   Err.Raise gErrhandler.LastErrNo, "ChkOrg", gErrhandler.LastErrMsg
End Sub

Private Function SearchData(mLock As clsLockUI) As Boolean
On Error GoTo ErrHandle

   SearchData = False
   
   Dim frm As frmACCS312s
   Set frm = New frmACCS312s
   frm.Show vbModal

   If Not frm.P_SELECTED Then GoTo BEFORE_EXIT

   mCustomerRef = frm.P_CUSTOMER_REF
   txtCustomerRef.Text = mCustomerRef
   mOrgId = frm.P_ORG_ID

   If GetBankOnline() Then
      Call SetLocalMode(mode:=Ready)
      
      If txtCustomerRef.Enabled And txtCustomerRef.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtCustomerRef.SetFocus
      End If
   Else
      mCustomerRef = ""
      mOldCustomerRef = ""
      mOrgId = ""
      Call SetLocalMode(mode:=Initial)
      GoTo BEFORE_EXIT
   End If

   SearchData = True

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GetBankOnline")
   Err.Raise gErrhandler.LastErrNo, "GetSendRequestBack", gErrhandler.LastErrMsg
End Function

Private Function GetBankOnline() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim cls As clsPipeData
   Dim clsReturn As clsPipeData
   Dim clsExp As clsPipeData
   Dim sData As String
   Dim Rowcount As Long
   Dim colCount As Long
   Dim totTransAmt As Double
   Dim mOrgCenter As String
   
   GetBankOnline = False

   strServiceName = "A3_GetBankOnline"

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "CUSTOMER_REF", mCustomerRef) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mOrgId) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, lngSout) Then: GoTo BEFORE_EXIT

   mOnlineId = gSaSc.SASDGetValue(lngSout, "ONLINE_ID")
   mOrgId = gSaSc.SASDGetValue(lngSout, "ORG_ID")
   mskOrgCode.tag = mOrgId
   mskOrgCode.Text = Format_Org(gSaSc.SASDGetValue(lngSout, "ORG_FULLCODE"))
   txtOrgName.Text = gSaSc.SASDGetValue(lngSout, "ORG_NAME")
   mOrgCenter = gSaSc.SASDGetValue(lngSout, "ORG_CENTER")

   Call SetClsTmpOrg(mskOrgCode.tag, mskOrgCode.Text, txtOrgName.Text, mOrgCenter)

   mBookBankId = gSaSc.SASDGetValue(lngSout, "BOOK_BANK_ID")
   mCustomerRef = gSaSc.SASDGetValue(lngSout, "CUSTOMER_REF")
   txtCustomerRef.Text = mCustomerRef
   mReqID = gSaSc.SASDGetValue(lngSout, "REQ_ID")
   txtReqNo.Text = gSaSc.SASDGetValue(lngSout, "REQ_NO")
   txtAvailableAmount.Text = Format_Number(gSaSc.SASDGetValue(lngSout, "REMAIN_REQ"))
   mBankID = gSaSc.SASDGetValue(lngSout, "BANK_ID")
   cboBank.Text = gSaSc.SASDGetValue(lngSout, "BANK_NAME")
   mskDate(CA_REFER_DATE).Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "REFER_DATE"))
   mskDate(CA_DEBIT_DATE).Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "DEBIT_DATE"))
   mskDate(CA_EFF_DATE).Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "EFF_DATE"), , True)
   txtFileName.Text = gSaSc.SASDGetValue(lngSout, "FILE_NAME")
   cboMaker.Text = gSaSc.SASDGetValue(lngSout, "MAKER_NAME")
   txtMakerPos.Text = gSaSc.SASDGetValue(lngSout, "MAKER_POS")
   cboAuthorize.Text = gSaSc.SASDGetValue(lngSout, "AUTHORIZE_NAME")
   txtAuthrizePos.Text = gSaSc.SASDGetValue(lngSout, "AUTHORIZE_POS")
   mTotTransAmt = Format_Number(gSaSc.SASDGetValue(lngSout, "TOT_TRANS_AMT"))
   txtSAPR3.Text = gSaSc.SASDGetValue(lngSout, "SAP_R3_NO")
   mskDate(CA_SAPR3_DATE).Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "GFMIS_PAY_DATE"), , True)
   mPVType = gSaSc.SASDGetValue(lngSout, "PV_TYPE")

   txtCreateUser.Text = gSaSc.SASDGetValue(lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "UPDATE_DATETIME"))

   mEstimateFlag = gSaSc.SASDGetValue(lngSout, "PV_ESTIMATE_FLAG")
   mSelectReqDoc = True

   sData = gSaSc.SASDGetValue(lngSout, "DTL_ROW_COUNT")
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(lngSout, "DTL_COL_COUNT")
   colCount = val(sData)
   mCArray.Clear
   If Rowcount > 0 Then
      Set cls = New clsPipeData
      If Not cls.Init(gSaSc, columnpipe, Rowcount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      totTransAmt = 0
      ReDim pData(GCOL.C_COUNT) As String
      Call cls.SetValue(GCOL.C_ACCOUNT_NO, "ACCOUNT_NO")
      Call cls.SetValue(GCOL.C_RECEIVER_NAME, "RECEIVER_NAME")
      Call cls.SetValue(GCOL.C_REFERENCE_NO, "REFERENCE_NO")
      Call cls.SetValue(GCOL.C_TRANS_AMT, "TRANS_AMT")
      Call cls.SetValue(GCOL.C_ONLINE_D_ID, "ONLINE_D_ID")
      Call cls.SetValue(GCOL.C_REC_BOOK_BANK_ID, "REC_BOOK_BANK_ID")
      Call cls.SetValue(GCOL.C_REQ_PER_ID, "REQ_PER_ID")
      Call cls.SetValue(GCOL.C_PV_ESTIMATE_FLAG, "PV_ESTIMATE_FLAG_D")

      For i = 0 To Rowcount - 1
         pData(GCOL.C_COL_SEQ) = mCArray.ItemCount + 1
         pData(GCOL.C_ACCOUNT_NO) = Format_BookBankNo(cls.GetValue(GCOL.C_ACCOUNT_NO))
         pData(GCOL.C_RECEIVER_NAME) = cls.GetValue(GCOL.C_RECEIVER_NAME)
         pData(GCOL.C_REFERENCE_NO) = cls.GetValue(GCOL.C_REFERENCE_NO)
         pData(GCOL.C_TRANS_AMT) = Format_Number(cls.GetValue(GCOL.C_TRANS_AMT))
         pData(GCOL.C_REC_BOOK_BANK_ID) = cls.GetValue(GCOL.C_REC_BOOK_BANK_ID)
         pData(GCOL.C_ONLINE_D_ID) = cls.GetValue(GCOL.C_ONLINE_D_ID)
         pData(GCOL.C_REQ_PER_ID) = cls.GetValue(GCOL.C_REQ_PER_ID)
         pData(GCOL.C_PV_ESTIMATE_FLAG) = cls.GetValue(GCOL.C_PV_ESTIMATE_FLAG)
         
         totTransAmt = totTransAmt + Round(val(UnFormat_Number(pData(GCOL.C_TRANS_AMT))), 2)
         mRecBookBankID = pData(GCOL.C_REC_BOOK_BANK_ID)

         mCArray.Add pData
      Next i

      mTotTransAmt = totTransAmt
      mOldTotTransAmt = mTotTransAmt
      txtTotal.Text = Format_Number(totTransAmt)

      mCGridEX.Rebind
   End If

   sData = gSaSc.SASDGetValue(lngSout, "REQ_DOC_ROW_COUNT")
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(lngSout, "REQ_DOC_COL_COUNT")
   colCount = val(sData)
   
   mCArrayReqDoc.Clear
   If Rowcount > 0 Then
      Set cls = New clsPipeData
      If Not cls.Init(gSaSc, columnpipe, Rowcount, GCOL_REQ_DOC.C_COUNT, lngSout) Then GoTo BEFORE_EXIT

      ReDim pData(GCOL_REQ_DOC.C_COUNT) As String
      Call cls.SetValue(GCOL_REQ_DOC.C_REQ_PER_ID, "DTL_REQ_PER_ID")
      Call cls.SetValue(GCOL_REQ_DOC.C_REC_BOOK_BANK_ID, "DTL_REC_BOOK_BANK_ID")
      Call cls.SetValue(GCOL_REQ_DOC.C_REQ_AMT, "DTL_TOT_TRANS_AMT")

      For i = 0 To Rowcount - 1
         pData(GCOL_REQ_DOC.C_REQ_PER_ID) = cls.GetValue(GCOL_REQ_DOC.C_REQ_PER_ID)
         pData(GCOL_REQ_DOC.C_REC_BOOK_BANK_ID) = cls.GetValue(GCOL_REQ_DOC.C_REC_BOOK_BANK_ID)
         pData(GCOL_REQ_DOC.C_REQ_AMT) = Format_Number(cls.GetValue(GCOL_REQ_DOC.C_REQ_AMT))

         mCArrayReqDoc.Add pData
      Next i
   End If

   GetBankOnline = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBankOnline")
   Err.Raise gErrhandler.LastErrNo, "GetSendRequestBack", gErrhandler.LastErrMsg
End Function

Private Sub SetDataDetail()
   Dim totTransAmt As Double
   Dim i As Integer
   Dim strAccountNo As String
   
   strAccountNo = Unformat_BookBankNo(mCArray(grdData.Row, GCOL.C_ACCOUNT_NO))
   
'   mskRecAcNo.Text = IIf(Unformat_BookBankNo(mCArray(grdData.Row, GCOL.C_ACCOUNT_NO)) = "", gConstAccount, mCArray(grdData.Row, GCOL.C_ACCOUNT_NO))
   mskRecAcNo.Text = IIf(strAccountNo = "", "", Format_BookBankNo(strAccountNo))
   txtAccountName.Text = mCArray(grdData.Row, GCOL.C_RECEIVER_NAME)
   txtDetail.Text = mCArray(grdData.Row, GCOL.C_REFERENCE_NO)
   txtTransAmt.Text = mCArray(grdData.Row, GCOL.C_TRANS_AMT)

   If mCArray.ItemCount > 0 Then
      For i = 1 To mCArray.ItemCount
         totTransAmt = totTransAmt + UnFormat_Number(mCArray(i, GCOL.C_TRANS_AMT))
      Next i

      mTotTransAmt = totTransAmt
      txtTotal.Text = Format_Number(totTransAmt)
   Else
      txtTotal.Text = ""
      mTotTransAmt = 0
   End If
End Sub

Private Sub txtCustomerRef_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   If iMode = Ready Then Call SetLocalMode(mode:=Initial)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCustomerRef_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCustomerRef_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtCustomerRef)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCustomerRef_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCustomerRef_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If iMode <> Initial And iMode <> Ready Then GoTo BEFORE_EXIT

   If Not AccValidate_Lengh(txtCustomerRef.Text, lblCusRef.Caption, 1, txtCustomerRef.maxLength, True, True) Then
      If txtCustomerRef.Enabled And txtCustomerRef.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtCustomerRef.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   mCustomerRef = Trim$(txtCustomerRef.Text)
   mOrgId = gUser.ORG_ID
   If GetBankOnline Then
      Call SetLocalMode(mode:=Ready)

      If txtCustomerRef.Enabled And txtCustomerRef.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtCustomerRef.SetFocus
      End If
   Else
      mCustomerRef = ""
      mOldCustomerRef = ""
      Call SetLocalMode(mode:=Initial)
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCustomerRef_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Call ClearReqNo

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If iMode <> Add Then GoTo BEFORE_EXIT

   If Not AccValidate_Lengh(txtReqNo.Text, lblReqNo.Caption, 1, txtReqNo.maxLength, True, True) Then
      If txtReqNo.Enabled And txtReqNo.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtReqNo.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If GetRefReq Then
      If txtReqNo.Enabled And txtReqNo.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtReqNo.SetFocus
      End If
   Else
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SaveData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim i As Long
Dim accCount As Integer
Dim lngRetCode As Long
Dim strRetMsg As String

   SaveData = False

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CUSTOMER_REF", Trim$(txtCustomerRef.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", mReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BANK_ID", mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REFER_DATE", DateDMY2YMD(mskDate(CA_REFER_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_DATE", DateDMY2YMD(mskDate(CA_DEBIT_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EFF_DATE", DateDMY2YMD(mskDate(CA_EFF_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FILE_NAME", Trim$(txtFileName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MAKER_NAME", Trim$(cboMaker.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MAKER_POS", Trim$(txtMakerPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUTHORIZE_NAME", Trim$(cboAuthorize.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUTHORIZE_POS", Trim$(txtAuthrizePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_TRANS_AMT", UnFormat_Number(txtTotal.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SAP_R3_NO", Trim$(txtSAPR3.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_PAY_DATE", DateDMY2YMD(mskDate(CA_SAPR3_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_BOOK_BANK_ID", mRecBookBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   accCount = 0
   For i = 1 To mCArray.ItemCount
      If Not SASDAddVar_Array(gSaSc, lngSin, "ACCOUNT_NO", Unformat_BookBankNo(mCArray(i, GCOL.C_ACCOUNT_NO)), accCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "RECEIVER_NAME", mCArray(i, GCOL.C_RECEIVER_NAME), accCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REFERENCE_NO", mCArray(i, GCOL.C_REFERENCE_NO), accCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "TRANS_AMT", UnFormat_Number(mCArray(i, GCOL.C_TRANS_AMT)), accCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REQ_PER_ID", mCArray(i, GCOL.C_REQ_PER_ID), accCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REC_BOOK_BANK_ID", mCArray(i, GCOL.C_REC_BOOK_BANK_ID), accCount) Then GoTo BEFORE_EXIT

      accCount = accCount + 1
   Next i

   If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", accCount) Then GoTo BEFORE_EXIT

   If iMode = edit Then
      If Not SASDAddVar(gSaSc, lngSin, "ONLINE_ID", mOnlineId) Then GoTo BEFORE_EXIT
   End If

   If Not mClsJournal.AddVar_InsAcc(lngSin) Then GoTo BEFORE_EXIT

   If iMode = edit Then
      If Not modUtil.CallService(gSaSc, "A3_UpdBankOnline", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.CallService(gSaSc, "A3_InsBankOnline", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
      mOnlineId = SASDGetValue(gSaSc, lngSout, "ONLINE_ID")
   End If

   mCustomerRef = Trim$(txtCustomerRef.Text)
   mOrgId = gUser.ORG_ID

   Call SetClsTmpOrg(gUser.ORG_ID, Format_Org(gUser.ORG_FULLCODE), gUser.ORG_NAME, gUser.ORG_CENTER)

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim retCode As Long
Dim retMsg As String

   DeleteData = False

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ONLINE_ID", mOnlineId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_DelBankOnline", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function LstBankOnlineForJournal() As Boolean
On Error GoTo ErrHandle

   LstBankOnlineForJournal = False

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim accCount As Integer

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   strServiceName = "A3_LstBankOnlineForJournal"

   Set mCArrayJournal = New CgrdArray
   mCArrayJournal.Init (GCOL_JR.C_JR_COUNT)
   mCArrayJournal.Clear

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ONLINE_ID", IIf(iMode = edit, mOnlineId, "")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CUSTOMER_REF", Trim$(txtCustomerRef.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", mReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_NO", Trim$(txtReqNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BANK_ID", mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_TRANS_AMT", UnFormat_Number(txtTotal.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PV_TYPE", mPVType) Then GoTo BEFORE_EXIT

   accCount = 0
   For i = 1 To mCArray.ItemCount
      If Not SASDAddVar_Array(gSaSc, lngSin, "REQ_PER_ID", mCArray(i, GCOL.C_REQ_PER_ID), accCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REC_BOOK_BANK_ID", mCArray(i, GCOL.C_REC_BOOK_BANK_ID), accCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "TRANS_AMT", UnFormat_Number(mCArray(i, GCOL.C_TRANS_AMT)), accCount) Then GoTo BEFORE_EXIT

      accCount = accCount + 1
   Next i

   If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", accCount) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))

   ReDim strData(GCOL_JR.C_JR_COUNT) As String
   Set cls = New clsPipeData
   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL_JR.C_JR_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(GCOL_JR.C_JR_JOURNAL_DESC, "JOURNAL_DESC")
      Call .SetValue(GCOL_JR.C_JR_EF_TYPE, "EF_TYPE")
      Call .SetValue(GCOL_JR.C_JR_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL_JR.C_JR_ACC_ID, "ACC_ID")
      Call .SetValue(GCOL_JR.C_JR_JR_FLAG, "JR_FLAG")
      Call .SetValue(GCOL_JR.C_JR_JR_AMT, "JR_AMT")

      For i = 1 To lngRowCount
         strData(GCOL_JR.C_JR_JOURNAL_DESC) = .GetValue(GCOL_JR.C_JR_JOURNAL_DESC)
         strData(GCOL_JR.C_JR_EF_TYPE) = .GetValue(GCOL_JR.C_JR_EF_TYPE)
         strData(GCOL_JR.C_JR_BUDGET_YEAR) = .GetValue(GCOL_JR.C_JR_BUDGET_YEAR)
         strData(GCOL_JR.C_JR_ACC_ID) = .GetValue(GCOL_JR.C_JR_ACC_ID)
         strData(GCOL_JR.C_JR_JR_FLAG) = .GetValue(GCOL_JR.C_JR_JR_FLAG)
         strData(GCOL_JR.C_JR_JR_AMT) = .GetValue(GCOL_JR.C_JR_JR_AMT)

         If Not mCArrayJournal.Add(strData) Then GoTo BEFORE_EXIT
      Next i
   End With

   LstBankOnlineForJournal = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LstBankOnlineForJournal")
   Err.Raise gErrhandler.LastErrNo, "LstBankOnlineForJournal", gErrhandler.LastErrMsg
End Function

Private Function LookUpAccJournal(Optional ByVal pInvertFlag As Boolean = False) As Boolean
On Error GoTo ErrHandle

   LookUpAccJournal = False

   Dim i As Integer
   Dim strJournalDesc As String
   Dim strEfType As String
   Dim strJrFlag As String
   Dim strJrAmt As String
   Dim strAccID As String
   Dim strBudgetYear As String
   Dim strJournalDate As String
   
   Dim strTmpEfType As String
   Dim strTmpJournalDesc As String

   
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize

   If Not LstBankOnlineForJournal() Then GoTo BEFORE_EXIT

   For i = 1 To mCArrayJournal.ItemCount
      strJournalDesc = mCArrayJournal(i, GCOL_JR.C_JR_JOURNAL_DESC)
      strEfType = mCArrayJournal(i, GCOL_JR.C_JR_EF_TYPE)
      strBudgetYear = mCArrayJournal(i, GCOL_JR.C_JR_BUDGET_YEAR)
      strJrFlag = mCArrayJournal(i, GCOL_JR.C_JR_JR_FLAG)
      strJrAmt = mCArrayJournal(i, GCOL_JR.C_JR_JR_AMT)
      strAccID = mCArrayJournal(i, GCOL_JR.C_JR_ACC_ID)
      strJournalDate = DateDMY2YMD(mskDate(1).Text)

      If (strEfType <> strTmpEfType Or strTmpJournalDesc <> strJournalDesc) Then
         Call mClsJournal.AddHeader(strBudgetYear, mskOrgCode.tag, strJournalDate, strJournalDesc, strEfType)
      End If

      Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, strAccID, "", "", "")
      strTmpEfType = strEfType
      strTmpJournalDesc = strJournalDesc
   Next i

   If Not mClsJournal.ShowLookUpAccJR Then
      GoTo BEFORE_EXIT
   End If

   LookUpAccJournal = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function SelectFile(PathName As String)
On Error GoTo ErrHandle

   cmdImportFromCsv.FileName = ""
   cmdImportFromCsv.DialogTitle = "ระบุชื่อ File"
   cmdImportFromCsv.InitDir = gAppPathReport
   cmdImportFromCsv.DefaultExt = "csv"
   cmdImportFromCsv.Flags = cdlOFNOverwritePrompt
   cmdImportFromCsv.Filter = "CSV (*.csv)|*.csv"
   cmdImportFromCsv.FilterIndex = 1
   cmdImportFromCsv.ShowOpen

   PathName = cmdImportFromCsv.FileName

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFIle")
   Err.Raise gErrhandler.LastErrNo, "SelectFIle", gErrhandler.LastErrMsg
End Function

Private Function ImportFile(pPath As String, ByRef pImportDataCArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
   Dim cls As clsImportFile

   Dim FileData As TextStream
   Dim arrData As Collection
   Dim pData() As String
   Dim pTmpData() As String
   Dim i As Long
   Dim strAccountNo As String
   Dim strReceiverName As String
   Dim strReferenceNo As String
   Dim strTransAmt As String

   ImportFile = False

   Set cls = New clsImportFile
   Set pImportDataCArray = New CgrdArray
   pImportDataCArray.Init (GCOL.C_COUNT)

   If Not cls.OpenFile(pPath, FileData, GCOL.C_COUNT) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT
   Set arrData = cls.data

   If Not arrData.count > 0 Then
      MsgBox GetMsg(Invalid_Data, "รายการผู้รับเงิน"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If

   ReDim pTmpData(GCOL_IMPORT.C_COUNT) As String
   For i = 1 To arrData.count
      ReDim pData(GCOL_IMPORT.C_COUNT) As String
      pData = arrData(i)

      strAccountNo = Unformat_BookBankNo(pData(GCOL_IMPORT.C_ACCOUNT_NO))
      strReceiverName = pData(GCOL_IMPORT.C_RECEIVER_NAME)
      strTransAmt = UnFormat_Number(pData(GCOL_IMPORT.C_TRANS_AMT))
      strReferenceNo = pData(GCOL_IMPORT.C_REFERENCE_NO)

      If Len(strAccountNo) >= REC_AC_NO_LENGTH And Len(strAccountNo) >= REC_AC_NO_LENGTH_GSB Then
         MsgBox GetMsg(Invalid_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If

'      If Not AccValidate_Lengh(strAccountNo, lblRecAcNo.Caption, REC_AC_NO_LENGTH, REC_AC_NO_LENGTH, True) Then
'            GoTo BEFORE_EXIT
'      End If

      If Not IsNumeric(strAccountNo) Then
         MsgBox GetMsg(Invalid_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If

      If pImportDataCArray.ItemCount > 0 Then
         If pImportDataCArray.FindItem(GCOL.C_ACCOUNT_NO, strAccountNo) > 0 Then
            MsgBox GetMsg(Duplicate_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      End If

      If mCArray.ItemCount > 0 Then
         If mCArray.FindItem(GCOL.C_ACCOUNT_NO, Format_BookBankNo(strAccountNo)) > 0 Then
            MsgBox GetMsg(Duplicate_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      End If

      If Not AccValidate_Number(strTransAmt, lblTransAmt.Caption, True, True) Then
         GoTo BEFORE_EXIT
      End If

      If Not AccValidate_Lengh(strReceiverName, lblAccountName.Caption, 1, txtAccountName.maxLength, True) Then
         GoTo BEFORE_EXIT
      End If

      If Not AccValidate_Lengh(strReferenceNo, lblDetail.Caption, 0, txtDetail.maxLength) Then
         GoTo BEFORE_EXIT
      End If

      pTmpData(GCOL.C_ACCOUNT_NO) = pData(GCOL_IMPORT.C_ACCOUNT_NO)
      pTmpData(GCOL.C_RECEIVER_NAME) = pData(GCOL_IMPORT.C_RECEIVER_NAME)
      pTmpData(GCOL.C_TRANS_AMT) = pData(GCOL_IMPORT.C_TRANS_AMT)
      pTmpData(GCOL.C_REFERENCE_NO) = pData(GCOL_IMPORT.C_REFERENCE_NO)

      pImportDataCArray.Add pTmpData
   Next i

   ImportFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportFile")
   Err.Raise gErrhandler.LastErrNo, "ImportFile", gErrhandler.LastErrMsg
End Function

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then GoTo BEFORE_EXIT

   If Not ValidateReqNo Then GoTo BEFORE_EXIT

   Dim i As Long
   Dim mPath As String
   Dim mImportDataCArray As CgrdArray
   Dim totTransAmt As Double

   Set mImportDataCArray = New CgrdArray
   Call mImportDataCArray.Init(GCOL.C_COUNT)

   Call SelectFile(mPath)
   Screen.MousePointer = vbHourglass
   If mPath = "" Then GoTo BEFORE_EXIT

   If Not ImportFile(mPath, mImportDataCArray) Then GoTo BEFORE_EXIT
   If mImportDataCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   ReDim pData(GCOL.C_COUNT) As String
   totTransAmt = UnFormat_Number(txtTotal.Text)
   If mPVType = "2" And mCArrayReqDoc.ItemCount > 1 Then
      For i = 1 To mCArrayReqDoc.ItemCount
         If mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REC_BOOK_BANK_ID) = "" Then
            mReqPerID = mCArrayReqDoc.data(i, GCOL_REQ_DOC.C_REQ_PER_ID)
            Exit For
         End If
      Next i
   End If

   For i = 1 To mImportDataCArray.ItemCount
      pData(GCOL.C_COL_SEQ) = i
      pData(GCOL.C_ACCOUNT_NO) = IIf(Unformat_BookBankNo(mImportDataCArray(i, GCOL.C_ACCOUNT_NO)) = "", gConstAccount, Format_BookBankNo(mImportDataCArray(i, GCOL.C_ACCOUNT_NO)))
      pData(GCOL.C_RECEIVER_NAME) = mImportDataCArray(i, GCOL.C_RECEIVER_NAME)
      pData(GCOL.C_REFERENCE_NO) = mImportDataCArray(i, GCOL.C_REFERENCE_NO)
      pData(GCOL.C_TRANS_AMT) = Format_Number(mImportDataCArray(i, GCOL.C_TRANS_AMT))
      pData(GCOL.C_REQ_PER_ID) = mReqPerID

      totTransAmt = totTransAmt + val(UnFormat_Number(pData(GCOL.C_TRANS_AMT)))

      mCArray.Add pData
   Next i

   Call MsgBox(GetMsg(Import_Complete), vbInformation)

   mCGridEX.Rebind

   mTotTransAmt = totTransAmt
   txtTotal.Text = Format_Number(totTransAmt)

   iDetailMode = Ready
   Call SetDtlLocalMode(mode:=iDetailMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateBookBankNo(mode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle

   ValidateBookBankNo = False
   Dim i As Integer
   Dim strAccountNo As String
   Dim strRecAcNo As String

   If mCArray.ItemCount > 0 Then
      For i = 1 To mCArray.ItemCount
         strAccountNo = Unformat_BookBankNo(mCArray(i, GCOL.C_ACCOUNT_NO))
         strRecAcNo = Unformat_BookBankNo(mskRecAcNo.Text)

         If mode = edit Then
            If i <> grdData.Row Then
               If (strRecAcNo = strAccountNo) Then
                  MsgBox GetMsg(Duplicate_Data, lblRecAcNo.Caption & " " & mskRecAcNo.Text), vbExclamation, MSG_TITLE_EXCLAMATION
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            If (strRecAcNo = strAccountNo) Then
               MsgBox GetMsg(Duplicate_Data, lblRecAcNo.Caption & " " & mskRecAcNo.Text), vbExclamation, MSG_TITLE_EXCLAMATION
               GoTo BEFORE_EXIT
            End If
         End If
      Next i
   End If

   ValidateBookBankNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBookBankNo")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailData() As Boolean
On Error GoTo ErrHandle

   ValidateDetailData = False

   Dim strAccountNo As String
   strAccountNo = Unformat_BookBankNo(mskRecAcNo.Text)

   If (Len(strAccountNo) <> REC_AC_NO_LENGTH And Len(strAccountNo) <> REC_AC_NO_LENGTH_GSB) Then
      MsgBox GetMsg(Invalid_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
      If mskRecAcNo.Enabled And mskRecAcNo.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         mskRecAcNo.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

'   If Not AccValidate_Lengh(strAccountNo, lblRecAcNo.Caption, REC_AC_NO_LENGTH, REC_AC_NO_LENGTH, True) Then
'      If mskRecAcNo.Enabled And mskRecAcNo.Visible Then
'         If Not mLock Is Nothing Then mLock.UnlockUI
'         mskRecAcNo.SetFocus
'      End If
'
'      GoTo BEFORE_EXIT
'   End If

   If Not IsNumeric(strAccountNo) Then
      MsgBox GetMsg(Invalid_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
      If mskRecAcNo.Enabled And mskRecAcNo.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         mskRecAcNo.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(strAccountNo) Then
      MsgBox GetMsg(Invalid_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Number(txtTransAmt.Text, lblTransAmt.Caption, True, True) Then
      If txtTransAmt.Enabled And txtTransAmt.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtTransAmt.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtAccountName.Text, lblAccountName.Caption, 1, txtAccountName.maxLength, True) Then
      If txtAccountName.Enabled And txtAccountName.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtAccountName.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtDetail.Text, lblDetail.Caption, 0, txtDetail.maxLength) Then
      If txtDetail.Enabled And txtDetail.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtDetail.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   ValidateDetailData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailData")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   Dim clsV As clsValidateCboOfficer
   Dim totRemainReqAmt As Double
   Dim totTransAmt As Double

   If Not AccValidate_Lengh(txtCustomerRef.Text, lblCusRef.Caption, 1, txtCustomerRef.maxLength, True, True) Then
      If txtCustomerRef.Enabled And txtCustomerRef.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtCustomerRef.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateReqNo Then GoTo BEFORE_EXIT

   If Not AccValidate_Date(mskDate(CA_REFER_DATE).Text, lblDate(CA_REFER_DATE).Caption, True, True) Then
      If mskDate(CA_REFER_DATE).Enabled And mskDate(CA_REFER_DATE).Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         mskDate(CA_REFER_DATE).SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If cboBank.listindex < 0 Or Len(cboBank.Text) = 0 Then
      MsgBox GetMsg(Require_Data_Combo, lblBank.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      If cboBank.Enabled And cboBank.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         cboBank.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDate(CA_DEBIT_DATE).Text, lblDate(CA_DEBIT_DATE).Caption, True, True) Then
      If mskDate(CA_DEBIT_DATE).Enabled And mskDate(CA_DEBIT_DATE).Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         mskDate(CA_REFER_DATE).SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_Compare(mskDate(CA_DEBIT_DATE).Text, mskDate(CA_REFER_DATE).Text, lblDate(CA_DEBIT_DATE).Caption, lblDate(CA_REFER_DATE).Caption, DATECMP_LESSER) Then
      If mskDate(CA_DEBIT_DATE).Enabled And mskDate(CA_DEBIT_DATE).Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         mskDate(CA_DEBIT_DATE).SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtFileName.Text, lblFileName.Caption, 1, txtFileName.maxLength, , True) Then
      If txtFileName.Enabled And txtFileName.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtFileName.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDate(CA_EFF_DATE).Text, lblDate(CA_EFF_DATE).Caption) Then
      If mskDate(CA_EFF_DATE).Enabled And mskDate(CA_EFF_DATE).Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         mskDate(CA_EFF_DATE).SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If DateDMY2YMD(mskDate(CA_EFF_DATE).Text) <> "" Then
      If Not AccValidate_Date_Compare(mskDate(CA_EFF_DATE).Text, mskDate(CA_REFER_DATE).Text, lblDate(CA_EFF_DATE).Caption, lblDate(CA_REFER_DATE).Caption, DATECMP_LESSER) Then
         If mskDate(CA_EFF_DATE).Enabled And mskDate(CA_EFF_DATE).Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            mskDate(CA_EFF_DATE).SetFocus
         End If
   
         GoTo BEFORE_EXIT
      End If

      If Not AccValidate_Date_Compare(mskDate(CA_EFF_DATE).Text, mskDate(CA_DEBIT_DATE).Text, lblDate(CA_EFF_DATE).Caption, lblDate(CA_DEBIT_DATE).Caption, DATECMP_LESSER) Then
         If mskDate(CA_EFF_DATE).Enabled And mskDate(CA_EFF_DATE).Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            mskDate(CA_EFF_DATE).SetFocus
         End If
   
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(Trim$(cboMaker.Text)) = 0 Then
      MsgBox GetMsg(Require_Data_Combo, lblMakerName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      If cboMaker.Enabled And cboMaker.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         cboMaker.SetFocus
      End If

      GoTo BEFORE_EXIT
   Else
      Set clsV = New clsValidateCboOfficer
      Call clsV.AddCombo(cboMaker)
      If Not clsV.Validate Then GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtMakerPos.Text, lblMakerPos.Caption, 1, txtMakerPos.maxLength, True, True) Then
      If txtMakerPos.Enabled And txtMakerPos.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtMakerPos.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(cboAuthorize.Text)) = 0 Then
      MsgBox GetMsg(Require_Data_Combo, lblAuthorizeName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      If cboAuthorize.Enabled And cboAuthorize.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         cboAuthorize.SetFocus
      End If

      GoTo BEFORE_EXIT
   Else
      Set clsV = New clsValidateCboOfficer
      Call clsV.AddCombo(cboAuthorize)
      If Not clsV.Validate Then GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtAuthrizePos.Text, lblAuthorizePos.Caption, 1, txtAuthrizePos.maxLength, True, True) Then
      If txtAuthrizePos.Enabled And txtAuthrizePos.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtAuthrizePos.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtSAPR3.Text, lblSAPR3.Caption, txtSAPR3.maxLength, txtSAPR3.maxLength, True, True) Then
      If txtSAPR3.Enabled And txtSAPR3.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtSAPR3.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDate(CA_SAPR3_DATE).Text, "วันที่บันทึกจ่ายเงินในระบบ GFMIS ", True, True) Then
      If mskDate(CA_SAPR3_DATE).Enabled And mskDate(CA_SAPR3_DATE).Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         mskDate(CA_SAPR3_DATE).SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If DateDMY2YMD(mskDate(CA_SAPR3_DATE).Text) <> "" Then
      If Not AccValidate_Date_Compare(mskDate(CA_SAPR3_DATE).Text, mskDate(CA_REFER_DATE).Text, "วันที่บันทึกจ่ายเงินในระบบ GFMIS ", lblDate(CA_REFER_DATE).Caption, DATECMP_LESSER) Then
         If mskDate(CA_SAPR3_DATE).Enabled And mskDate(CA_SAPR3_DATE).Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            mskDate(CA_SAPR3_DATE).SetFocus
         End If

         GoTo BEFORE_EXIT
      End If

      If Not AccValidate_Date_Compare(mskDate(CA_SAPR3_DATE).Text, mskDate(CA_DEBIT_DATE).Text, "วันที่บันทึกจ่ายเงินในระบบ GFMIS ", lblDate(CA_DEBIT_DATE).Caption, DATECMP_LESSER) Then
         If mskDate(CA_SAPR3_DATE).Enabled And mskDate(CA_SAPR3_DATE).Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            mskDate(CA_SAPR3_DATE).SetFocus
         End If

         GoTo BEFORE_EXIT
      End If

      If DateDMY2YMD(mskDate(CA_EFF_DATE).Text) <> "" Then
         If Not AccValidate_Date_Compare(mskDate(CA_SAPR3_DATE).Text, mskDate(CA_EFF_DATE).Text, "วันที่บันทึกจ่ายเงินในระบบ GFMIS ", lblDate(CA_EFF_DATE).Caption, DATECMP_GREATER) Then
            If mskDate(CA_SAPR3_DATE).Enabled And mskDate(CA_SAPR3_DATE).Visible Then
               If Not mLock Is Nothing Then mLock.UnlockUI
               mskDate(CA_SAPR3_DATE).SetFocus
            End If
   
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If mCArray.ItemCount <= 0 Then
      MsgBox GetMsg(Require_Data_InGrid, "รายการผู้รับเงิน"), vbExclamation, MSG_TITLE_EXCLAMATION
      If cmdAddDetail.Enabled And cmdAddDetail.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         cmdAddDetail.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not ValidateGrdDetailData Then GoTo BEFORE_EXIT

   totRemainReqAmt = Round(val(UnFormat_Number(Trim$(txtAvailableAmount.Text))), 2)
   totTransAmt = Round(val(UnFormat_Number(Trim$(txtTotal.Text))), 2)
   If totTransAmt > 0 Then
      If totTransAmt > (totRemainReqAmt + IIf(iMode = edit, mOldTotTransAmt, 0)) Then
         MsgBox "จำนวนเงินโอนรวม ต้องไม่มากกว่าจำนวนเงินคงเหลือของฎีกานี้", vbExclamation, MSG_TITLE_EXCLAMATION
         If cmdAddDetail.Enabled And cmdAddDetail.Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            cmdAddDetail.SetFocus
         End If
   
         GoTo BEFORE_EXIT
      End If
   Else
         MsgBox "จำนวนเงินโอนรวม ต้องมากกว่าศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
         If cmdAddDetail.Enabled And cmdAddDetail.Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            cmdAddDetail.SetFocus
         End If
   
         GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Sub cmdReqDoc_Enabled()
On Error GoTo ErrHandle

   cmdReqDoc.Enabled = mReqID <> "" And (iMode = Add)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdReqDoc_Enabled")
   Err.Raise gErrhandler.LastErrNo, "cmdReqDoc_Enabled", gErrhandler.LastErrMsg
End Sub

Private Sub ClearReqNo()
On Error GoTo ErrHandle

   mReqID = ""
   mReqDate = ""
   mPVType = ""

   Call cmdReqDoc_Enabled

   Call ClearReqDoc

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearReqNo")
   Err.Raise gErrhandler.LastErrNo, "ClearReqNo", gErrhandler.LastErrMsg
End Sub

Private Sub ClearReqDoc()
On Error GoTo ErrHandle

   mReqPerID = ""
   mSupplierID = ""
   mRecBookBankID = ""
   mRequestOrTax = ""
   mEstimateFlag = ""
   txtAvailableAmount.Text = ""
   mSelectReqDoc = False
   mCArrayReqDoc.Clear

   Call ClearGrid
   If iMode = Add Or iMode = edit Then
      iDetailMode = Ready
      Call SetDtlLocalMode(mode:=iDetailMode)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearReqDoc")
   Err.Raise gErrhandler.LastErrNo, "ClearReqDoc", gErrhandler.LastErrMsg
End Sub

Private Function GetRefReq() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long

   Dim Rowcount As Long
   Dim sData  As String
   Dim pData()  As String
   Dim cls As clsPipeData

   GetRefReq = False

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_REQ_NO", Trim$(txtReqNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_REQ_NO", Trim$(txtReqNo.Text)) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", REQUEST_TYPE_2) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", REQUEST_STATUS_Y) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SRH_OPTION", "B") Then: GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_LstRequest", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then: GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, lngSout) Then: GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(lngSout, "ROW_COUNT")
   Rowcount = val(sData)
   If Rowcount <> 1 Then GoTo BEFORE_EXIT

   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, columnpipe, Rowcount, GCOL_REF_REQ.C_REF_REQ_COUNT, lngSout) Then GoTo BEFORE_EXIT

   ReDim pData(GCOL_REF_REQ.C_REF_REQ_COUNT) As String

   Call cls.SetValue(GCOL_REF_REQ.C_REQ_ID, "REQ_ID")
   Call cls.SetValue(GCOL_REF_REQ.C_REQ_NO, "REQ_NO")
   Call cls.SetValue(GCOL_REF_REQ.C_REQ_DATE, "REQ_DATE")
   Call cls.SetValue(GCOL_REF_REQ.C_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(GCOL_REF_REQ.C_PV_TYPE, "PV_TYPE")

   Call ClearReqNo

   txtReqNo.Text = cls.GetValue(GCOL_REF_REQ.C_REQ_NO)
   mReqID = cls.GetValue(GCOL_REF_REQ.C_REQ_ID)
   mReqDate = ThaiDate(cls.GetValue(GCOL_REF_REQ.C_REQ_DATE))
   mPVType = cls.GetValue(GCOL_REF_REQ.C_PV_TYPE)
   
   Call cmdReqDoc_Enabled

   GetRefReq = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetRefReq")
   Err.Raise gErrhandler.LastErrNo, "GetRefReq", gErrhandler.LastErrMsg
End Function

Private Function ValidateReqNo() As Boolean
On Error GoTo ErrHandle

   ValidateReqNo = False

   If Not AccValidate_Lengh(txtReqNo.Text, lblReqNo.Caption, 1, txtReqNo.maxLength, True, True) Then
      If txtReqNo.Enabled And txtReqNo.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtReqNo.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Len(mReqID) = 0 Then
      MsgBox GetMsg(Missing_Data, lblReqNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      If txtReqNo.Enabled And txtReqNo.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtReqNo.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   If Not mSelectReqDoc Then
      MsgBox GetMsg(Reguire_OptionButton, "รายการผู้ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      If cmdReqDoc.Enabled And cmdReqDoc.Visible Then
         If Not mLock Is Nothing Then mLock.UnlockUI
         cmdReqDoc.SetFocus
      End If

      GoTo BEFORE_EXIT
   End If

   ValidateReqNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateReqNo")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Function ValidateGrdDetailData() As Boolean
On Error GoTo ErrHandle
   ValidateGrdDetailData = False

   Dim i As Integer
   Dim strAccountNo As String
   Dim strReceiverName As String
   Dim strReferenceNo As String
   Dim strTransAmt As String

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   For i = 1 To mCArray.ItemCount
      strAccountNo = Unformat_BookBankNo(mCArray(i, GCOL.C_ACCOUNT_NO))
      strReceiverName = mCArray(i, GCOL.C_RECEIVER_NAME)
      strReferenceNo = mCArray(i, GCOL.C_REFERENCE_NO)
      strTransAmt = UnFormat_Number(mCArray(i, GCOL.C_TRANS_AMT))

      If (Len(strAccountNo) <> REC_AC_NO_LENGTH And Len(strAccountNo) <> REC_AC_NO_LENGTH_GSB) Then
         MsgBox GetMsg(Invalid_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
         If grdData.Enabled And grdData.Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            grdData.RowSelected(i) = True
            grdData.SetFocus
         End If

         GoTo BEFORE_EXIT
      End If

'      If Not AccValidate_Lengh(strAccountNo, lblRecAcNo.Caption, REC_AC_NO_LENGTH, REC_AC_NO_LENGTH, True) Then
'         If grdData.Enabled And grdData.Visible Then
'            If Not mLock Is Nothing Then mLock.UnlockUI
'            grdData.RowSelected(i) = True
'            grdData.SetFocus
'         End If
'
'         GoTo BEFORE_EXIT
'      End If

      If Not IsNumeric(strAccountNo) Then
         MsgBox GetMsg(Invalid_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
         If mskRecAcNo.Enabled And mskRecAcNo.Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            mskRecAcNo.SetFocus
         End If
   
         GoTo BEFORE_EXIT
      End If

'      If mCArray.FindItem(GCOL.C_ACCOUNT_NO, Format_BookBankNo(strAccountNo)) > 1 Then
'         MsgBox GetMsg(Duplicate_Data, lblRecAcNo.Caption & " " & Format_BookBankNo(strAccountNo)), vbExclamation, MSG_TITLE_EXCLAMATION
'         If grdData.Enabled And grdData.Visible Then
'            If Not mLock Is Nothing Then mLock.UnlockUI
'            grdData.RowSelected(i) = True
'            grdData.SetFocus
'         End If
'
'         GoTo BEFORE_EXIT
'      End If

      If Not AccValidate_Number(strTransAmt, lblTransAmt.Caption, True, True) Then
         If grdData.Enabled And grdData.Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            grdData.RowSelected(i) = True
            grdData.SetFocus
         End If

         GoTo BEFORE_EXIT
      End If

      If Not AccValidate_Lengh(strReceiverName, lblAccountName.Caption, 1, txtAccountName.maxLength, True) Then
         If grdData.Enabled And grdData.Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            grdData.RowSelected(i) = True
            grdData.SetFocus
         End If

         GoTo BEFORE_EXIT
      End If
   
      If Not AccValidate_Lengh(strReferenceNo, lblDetail.Caption, 0, txtDetail.maxLength) Then
         If grdData.Enabled And grdData.Visible Then
            If Not mLock Is Nothing Then mLock.UnlockUI
            grdData.RowSelected(i) = True
            grdData.SetFocus
         End If

         GoTo BEFORE_EXIT
      End If

   Next i

   ValidateGrdDetailData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGrdDetailData")
   Err.Raise gErrhandler.LastErrNo, "ValidateGrdDetailData", gErrhandler.LastErrMsg
End Function

Public Sub SetClsTmpOrg(ByVal pOrgId As String, ByVal pOrgFullcode As String, ByVal pOrgName As String, ByVal pOrgCenter As String)
On Error GoTo ErrHandle

   Set mClsTmpOrg = New clsOrg
   If pOrgId = "" Then GoTo BEFORE_EXIT
   mClsTmpOrg.ORG_ID = pOrgId
   mClsTmpOrg.ORG_FULLCODE = pOrgFullcode
   mClsTmpOrg.ORG_NAME = pOrgName
   mClsTmpOrg.ORG_CENTER = pOrgCenter

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetClsTmpOrg")
   Err.Raise gErrhandler.LastErrNo, "SetClsTmpOrg", gErrhandler.LastErrMsg
End Sub

Public Function GetAccountFormat(cbo As ComboBox, ByRef accountStyle As String, ByRef accountFormat As String) As Integer
On Error GoTo ErrHandle
   Dim i As Long
   Dim iBookBankNoMaxUnit As Integer
   iBookBankNoMaxUnit = 0
   accountStyle = ""
   accountFormat = ""

   If cboBank.listindex <= 0 Then GoTo BEFORE_EXIT
   If mArrayBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT) <> "" Then
      iBookBankNoMaxUnit = CInt(mArrayBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT))
   End If

   If iBookBankNoMaxUnit = 10 Then
      accountStyle = gConstAccount
      accountFormat = gConstAccountFormat
   ElseIf iBookBankNoMaxUnit = 12 Then
      accountStyle = gConstAccount_GSB
      accountFormat = gConstAccountFormat_GSB
   Else
      accountStyle = ""
      accountFormat = ""
   End If

   GetAccountFormat = iBookBankNoMaxUnit
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAccountFormat")
   Err.Raise gErrhandler.LastErrNo, "GetListIndexByText", gErrhandler.LastErrMsg
End Function
