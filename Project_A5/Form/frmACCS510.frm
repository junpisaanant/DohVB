VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS510 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "frmACCS509"
   ClientHeight    =   7110
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7110
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAdjust 
      Caption         =   "..."
      Height          =   300
      Left            =   5640
      TabIndex        =   65
      Top             =   6600
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2820
      TabIndex        =   62
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   52
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   50
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6500
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11715
      Begin VB.OptionButton optAdjSeqNo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปรับปรุงครั้งที่ 2"
         Height          =   255
         Index           =   1
         Left            =   5640
         TabIndex        =   64
         Top             =   1360
         Width           =   1455
      End
      Begin VB.OptionButton optAdjSeqNo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปรับปรุงครั้งที่ 1"
         Height          =   255
         Index           =   0
         Left            =   4155
         TabIndex        =   63
         Top             =   1360
         Width           =   1455
      End
      Begin VB.ComboBox cboType 
         Height          =   315
         Left            =   1740
         Style           =   2  'Dropdown List
         TabIndex        =   61
         Top             =   1330
         Width           =   2355
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1740
         TabIndex        =   55
         Top             =   580
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.ComboSelect cboOfficer 
         Height          =   315
         Left            =   8355
         TabIndex        =   53
         Top             =   960
         Width           =   3250
         _ExtentX        =   5741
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
      Begin VB.Frame fraAccDetail 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดการลงบัญชี"
         Height          =   3540
         Left            =   180
         TabIndex        =   10
         Top             =   2460
         Width           =   11415
         Begin VB.OptionButton optDebit 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เดบิต"
            Height          =   255
            Left            =   1500
            TabIndex        =   19
            Top             =   2235
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton optCredit 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เครดิต"
            Height          =   255
            Left            =   2460
            TabIndex        =   18
            Top             =   2235
            Width           =   855
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   9480
            TabIndex        =   17
            Top             =   2250
            Width           =   1455
         End
         Begin VB.CommandButton cmdAccount 
            Caption         =   "..."
            Height          =   320
            Left            =   2400
            TabIndex        =   12
            Top             =   2610
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAmount 
            Height          =   315
            Left            =   1500
            TabIndex        =   11
            Top             =   3000
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   1
            NoChange        =   -1  'True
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
         Begin EMS.SmartTextBox txtCredit 
            Height          =   315
            Left            =   9165
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1845
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtDebit 
            Height          =   315
            Left            =   7455
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   1845
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin GridEX20.GridEX grdData 
            Height          =   1480
            Left            =   360
            TabIndex        =   20
            Top             =   285
            Width           =   10545
            _ExtentX        =   18600
            _ExtentY        =   2619
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            TabKeyBehavior  =   1
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            SelectionStyle  =   1
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            ItemCount       =   1
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS510.frx":0000
            FormatStyle(2)  =   "frmACCS510.frx":015C
            FormatStyle(3)  =   "frmACCS510.frx":020C
            FormatStyle(4)  =   "frmACCS510.frx":02C0
            FormatStyle(5)  =   "frmACCS510.frx":0398
            FormatStyle(6)  =   "frmACCS510.frx":0450
            FormatStyle(7)  =   "frmACCS510.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS510.frx":0550
         End
         Begin EMS.SmartTextBox txtAccountName 
            Height          =   315
            Left            =   2775
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   2610
            Width           =   6390
            _ExtentX        =   11271
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtAccountCode 
            Height          =   315
            Left            =   1500
            TabIndex        =   22
            Top             =   2610
            Width           =   885
            _ExtentX        =   1561
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9480
            TabIndex        =   16
            Top             =   2640
            Width           =   1455
         End
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   9480
            TabIndex        =   15
            Top             =   3045
            Width           =   1455
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   9480
            TabIndex        =   58
            Top             =   2640
            Width           =   1455
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   9480
            TabIndex        =   57
            Top             =   3045
            Width           =   1455
         End
         Begin VB.Label lblAccountType 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ลงบัญชีด้าน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   600
            TabIndex        =   27
            Top             =   2235
            Width           =   810
         End
         Begin VB.Label lblAccount 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสบัญชีเงินทุนฯ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   195
            TabIndex        =   26
            Top             =   2670
            Width           =   1215
         End
         Begin VB.Label lblAmount 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   645
            TabIndex        =   25
            Top             =   3075
            Width           =   765
         End
         Begin VB.Label lblUnit 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            Height          =   195
            Left            =   3510
            TabIndex        =   24
            Top             =   3075
            Width           =   285
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00E8EFE0&
            Caption         =   "รวม"
            Height          =   195
            Left            =   6930
            TabIndex        =   23
            Top             =   1890
            Width           =   495
         End
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   2430
         TabIndex        =   9
         Top             =   205
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   5310
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   587
         Width           =   375
      End
      Begin VB.CommandButton cmdDocID 
         Caption         =   "..."
         Height          =   300
         Left            =   3690
         TabIndex        =   5
         Top             =   967
         Width           =   375
      End
      Begin EMS.SmartTextBox txtAccountID 
         Height          =   315
         Left            =   8355
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   210
         Width           =   1640
         _ExtentX        =   2884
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
      Begin EMS.SmartTextBox txtJournalNo 
         Height          =   315
         Left            =   1740
         TabIndex        =   7
         Top             =   960
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2820
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   210
         Width           =   3660
         _ExtentX        =   6456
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Left            =   4170
         TabIndex        =   38
         Top             =   587
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDate 
         Height          =   315
         Left            =   10560
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   210
         Width           =   1040
         _ExtentX        =   1826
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
      Begin EMS.SmartTextBox txtType 
         Height          =   315
         Left            =   8355
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   580
         Width           =   3240
         _ExtentX        =   5715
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
      Begin EMS.SmartTextBox txtPosition 
         Height          =   315
         Left            =   8355
         TabIndex        =   41
         Top             =   1330
         Width           =   3240
         _ExtentX        =   5715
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
      Begin MSMask.MaskEdBox MskOrg 
         Height          =   315
         Left            =   1740
         TabIndex        =   51
         Top             =   205
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDetail 
         Height          =   645
         Left            =   1740
         TabIndex        =   56
         Top             =   1700
         Width           =   9850
         _ExtentX        =   17383
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   500
         MultiLine       =   -1  'True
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   28
         Top             =   5940
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   36
            Top             =   180
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   35
            Top             =   180
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   34
            Top             =   180
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   33
            Top             =   180
            Width           =   435
         End
      End
      Begin VB.Label lblJournalFlag 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทการลงบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   315
         TabIndex        =   60
         Top             =   1390
         Width           =   1335
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่บันทึกบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3000
         TabIndex        =   59
         Top             =   640
         Width           =   1095
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   780
         TabIndex        =   54
         Top             =   640
         Width           =   870
      End
      Begin VB.Label lblDepartment 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   960
         TabIndex        =   49
         Top             =   270
         Width           =   690
      End
      Begin VB.Label lblDocID 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่อ้างอิงการลงบัญชี"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   105
         TabIndex        =   48
         Top             =   1020
         Width           =   1545
      End
      Begin VB.Label lblAccountID 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิงใบสำคัญเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6915
         TabIndex        =   47
         Top             =   270
         Width           =   1365
      End
      Begin VB.Label lblDetail 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการลงบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   60
         TabIndex        =   46
         Top             =   1710
         Width           =   1590
      End
      Begin VB.Label lblAccountDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10040
         TabIndex        =   45
         Top             =   270
         Width           =   480
      End
      Begin VB.Label lblType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทใบสำคัญ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7125
         TabIndex        =   44
         Top             =   640
         Width           =   1155
      End
      Begin VB.Label lblPosition 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7680
         TabIndex        =   43
         Top             =   1390
         Width           =   600
      End
      Begin VB.Label lblUser 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7545
         TabIndex        =   42
         Top             =   1020
         Width           =   735
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   3
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   0
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   2
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4215
      TabIndex        =   1
      Top             =   6600
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS510"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS510"
Private Const SCREEN_ID As String = "ACCS510"
Private Const TITLE_NAME As String = "การบันทึก/ปรับปรุงบัญชี"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mORG_ID As String
Private mAcc_id As String
Private mJOURNAL_ID As String
Private bFrom513 As Boolean
Private mBudgetYear As String
Private iMode As Enum_ScrMode
Private iModeDetail As Enum_ScrMode
Private mTmpBB_MONTH As String
Private mTmpBB_YEAR As String
Private mTmpBUDGET_YEAR As String
Private mJournalNO As String
Private gRefDocType As String
Private gJournalFlag As String

Private Enum col
   C_ACC_NAME_G = 0
   C_ACC_CODE
   C_DR_AMT
   C_CR_AMT
   C_ACC_ID
   C_ACC_NAME
   C_COUNT
End Enum

Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Let pFrom513(bVal As Boolean)
   bFrom513 = bVal
End Property

Public Property Let BB_MONTH(val As String)
   mTmpBB_MONTH = val
End Property

Public Property Let BB_YEAR(val As String)
   mTmpBB_YEAR = val
End Property

Public Property Let budgetYear(val As String)
   mTmpBUDGET_YEAR = val
   mBudgetYear = val
End Property

Public Property Let JournalNO(val As String)
   mJournalNO = val
End Property


Private Sub DoExit()
On Error GoTo ErrHandle
   
   Dim frm513 As frmACCS513_1
   Set frm513 = New frmACCS513_1
   If bFrom513 Then
      frm513.BUDGET_YEAR = mTmpBUDGET_YEAR
      frm513.MM_MONTH = mTmpBB_MONTH
      
      frm513.MM_YEAR = mTmpBB_YEAR
      frm513.pF510 = True
      Load frm513
      Call Openform_Child(frm513)
   End If
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next obj
   mskDate.Text = gConstMskDate
   cboOfficer.Text = ""
   txtYear.Text = gUser.Default_Budget_Year

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" And _
         obj.name <> "txtYear" And obj.name <> "txtJournalNo" Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next obj
   mskDate.Text = gConstMskDate
   cboOfficer.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub
Private Sub ClearDetail()
On Error GoTo ErrHandle

   txtAccountCode.Text = ""
   txtAccountName.Text = ""
   optDebit.value = True
   optCredit.value = False
   txtAmount.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub
Private Sub SetControlDetail(value As Boolean)
On Error GoTo ErrHandle

   optDebit.Enabled = value
   optCredit.Enabled = value
   txtAccountCode.Locked = Not value
   cmdAccount.Enabled = value
   txtAmount.Locked = Not value
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlDetail")
   Err.Raise gErrhandler.LastErrNo, "SetControlDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeLocal(mode As Enum_ScrMode)
On Error GoTo ErrHandle

'------------ Set Command -----------
   Select Case mode
      Case Initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdDocID.Visible = True
         cmdDocID.Enabled = cBoolTag(cmdDocID.tag)
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         optAdjSeqNo(0).Visible = False
         optAdjSeqNo(1).Visible = False
         
      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = False
         cmdSearch.Enabled = False
         cmdDocID.Visible = True
         cmdDocID.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         
      Case edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = False
         cmdSearch.Enabled = False
         cmdDocID.Visible = True
         cmdDocID.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
                 
      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         
         If gRefDocType = "A500" And gUser.ORG_ID = mORG_ID Then
            cmdDelete.Visible = True
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         Else
            cmdDelete.Visible = False
            cmdDelete.Enabled = False
         End If
         
         If gRefDocType = "A501" Then
            cmdEdit.Enabled = False
            cmdEdit.Visible = False
         End If
                  
         cmdDocID.Visible = True
         cmdDocID.Enabled = cBoolTag(cmdDocID.tag)
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
   End Select

'------------ Set Control -----------
   Select Case mode
      Case Initial
         txtYear.Locked = False
         txtJournalNo.Locked = False
         mskDate.Enabled = False
         cmdDate.Enabled = False
         cboOfficer.Enabled = False
         txtPosition.Locked = True
         txtDetail.Locked = True
         grdData.Enabled = False
         cboType.Enabled = False
         
         If gUser.ORG_CENTER = "Y" Then
            MskOrg.Enabled = True
            cmdOrg.Enabled = True
         Else
            MskOrg.Enabled = False
            cmdOrg.Enabled = False
         End If
         Call SetButtonDetail(Accept)
                  
      Case Ready
         txtYear.Locked = False
         txtJournalNo.Locked = False
         mskDate.Enabled = False
         cmdDate.Enabled = False
         cboOfficer.Enabled = False
         txtPosition.Locked = True
         txtDetail.Locked = True
         grdData.Enabled = True
         cboType.Enabled = False
         
         If gUser.ORG_CENTER = "Y" Then
            MskOrg.Enabled = True
            cmdOrg.Enabled = True
         Else
            MskOrg.Enabled = False
            cmdOrg.Enabled = False
         End If
         
         optAdjSeqNo(0).Enabled = False
         optAdjSeqNo(1).Enabled = False
         
         Call SetButtonDetail(Accept)
      
      Case Add
         txtYear.Locked = False
         txtJournalNo.Locked = True
         mskDate.Enabled = True
         cmdDate.Enabled = True
         cboOfficer.Enabled = True
         txtPosition.Locked = False
         txtDetail.Locked = False
         grdData.Enabled = True
         cboType.listindex = 0
         If cBoolTag(cmdAdjust.tag) = True Then
            cboType.Enabled = True
         Else
            cboType.Enabled = False
         End If
         optAdjSeqNo(0).Enabled = True
         optAdjSeqNo(1).Enabled = True
         
         MskOrg.Enabled = False
         cmdOrg.Enabled = False
         Call SetButtonDetail(Initial)
      
      Case edit
         txtYear.Locked = True
         txtJournalNo.Locked = True
         
         If gRefDocType = "A500" Then
            mskDate.Enabled = True
            cmdDate.Enabled = True
         Else
            mskDate.Enabled = False
            cmdDate.Enabled = True
         End If
         
         cboOfficer.Enabled = True
         txtPosition.Locked = False
         txtDetail.Locked = False
         grdData.Enabled = True
         MskOrg.Enabled = False
         cmdOrg.Enabled = False
         
         If gRefDocType <> "A500" Then
            cboType.Enabled = False
            optAdjSeqNo(0).Enabled = False
            optAdjSeqNo(1).Enabled = False
         Else
            If cBoolTag(cmdAdjust.tag) = True Then
               cboType.Enabled = True
            Else
               cboType.Enabled = False
            End If
            optAdjSeqNo(0).Enabled = True
            optAdjSeqNo(1).Enabled = True
         End If
                  
         Call SetButtonDetail(Ready)
   
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeLocal")
   Err.Raise gErrhandler.LastErrNo, "SetModeLocal", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   MskOrg.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   txtYear.tabIndex = Index
   Index = Index + 1
   mskDate.tabIndex = Index
   Index = Index + 1
   cmdDate.tabIndex = Index
   Index = Index + 1
   txtJournalNo.tabIndex = Index
   Index = Index + 1
   cmdDocID.tabIndex = Index
   Index = Index + 1
   cboType.tabIndex = Index
   Index = Index + 1
   optAdjSeqNo(0).tabIndex = Index
   Index = Index + 1
   optAdjSeqNo(1).tabIndex = Index
   Index = Index + 1
   cboOfficer.tabIndex = Index
   Index = Index + 1
   txtPosition.tabIndex = Index
   Index = Index + 1
   txtDetail.tabIndex = Index
   Index = Index + 1
   optDebit.tabIndex = Index
   Index = Index + 1
   optCredit.tabIndex = Index
   Index = Index + 1
   txtAccountCode.tabIndex = Index
   Index = Index + 1
   cmdAccount.tabIndex = Index
   Index = Index + 1
   txtAmount.tabIndex = Index
   Index = Index + 1
   cmdAddList.tabIndex = Index
   Index = Index + 1
   cmdEditList.tabIndex = Index
   Index = Index + 1
   cmdDeleteList.tabIndex = Index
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
   cmdExit.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   Dim sCR_AMT As String
   Dim sDR_AMT As String
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row
   sCR_AMT = mCArray.data(i, col.C_CR_AMT)
   sDR_AMT = mCArray.data(i, col.C_DR_AMT)
   
   If sCR_AMT <> "-" Then
      optCredit.value = True
      txtAmount.Text = sCR_AMT
   End If
   
   If sDR_AMT <> "-" Then
      optDebit.value = True
      txtAmount.Text = sDR_AMT
   End If

   txtAccountCode.Text = mCArray.data(i, col.C_ACC_CODE)
   mAccID = mCArray.data(i, col.C_ACC_ID)
   txtAccountCode.tag = mAccID
   txtAccountName.Text = mCArray.data(i, col.C_ACC_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate.Text, True, , lblDate.Caption, , False) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   If GetBudgetYear(mskDate.Text) <> txtYear.Text Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDate.Caption, " [ต้องอยู่ในปีงบประมาณเดียวกัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboType.listindex < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblJournalFlag.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboType.Visible And cboType.Enabled Then cboType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboType.listindex = 1 And optAdjSeqNo(0).value = False And optAdjSeqNo(1).value = False Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปรับปรุงครั้งที่", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If optAdjSeqNo(0).Visible And optAdjSeqNo(0).Enabled Then optAdjSeqNo(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboOfficer.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblUser.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboOfficer.Visible And cboOfficer.Enabled Then cboOfficer.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtPosition.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPosition.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPosition.Visible And txtPosition.Enabled Then txtPosition.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtDetail.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDetail.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDetail.Visible And txtDetail.Enabled Then txtDetail.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.RowCount > 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดการลงบัญชี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdAddList.Visible And cmdAddList.Enabled Then cmdAddList.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboOfficer, False)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sBUDGET_YEAR As String
   Dim sJOURNAL_DATE As String
   Dim sJOURNAL_DESCRIPTION As String
   Dim sREF_DOC_TYPE As String
   Dim sEF_TYPE As String
   Dim sJOURNALIST_NAME As String
   Dim sJOURNALIST_POS As String
   Dim sRECORD_COUNT As String
   Dim sType As String
   Dim adjSeqNo As String

   Dim i As Long

   SaveData = False
   
   sBUDGET_YEAR = Trim$(txtYear.Text)
   sJOURNAL_DATE = DateDMY2YMD(mskDate.Text)
   sJOURNAL_DESCRIPTION = Trim$(txtDetail.Text)
   sREF_DOC_TYPE = "A500"
   sEF_TYPE = "EF18"
   sJOURNALIST_NAME = Trim$(cboOfficer.Text)
   sJOURNALIST_POS = Trim$(txtPosition.Text)
   sRECORD_COUNT = grdData.RowCount
   adjSeqNo = ""
   
   Select Case cboType.listindex
      Case 0
         sType = "N"
      Case 1
         sType = "A"
   End Select
   
   If sType = "A" Then
        If optAdjSeqNo(0).value = True Then
            adjSeqNo = "1"
        Else
            adjSeqNo = "2"
        End If
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE", sJOURNAL_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DESCRIPTION", sJOURNAL_DESCRIPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_FLAG", sType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_SEQ_NO", adjSeqNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", sRECORD_COUNT) Then GoTo BEFORE_EXIT
   If sJOURNALIST_NAME <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNALIST_NAME", sJOURNALIST_NAME) Then GoTo BEFORE_EXIT
   End If
   If sJOURNALIST_POS <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNALIST_POS", sJOURNALIST_POS) Then GoTo BEFORE_EXIT
   End If
   
   For i = 0 To grdData.RowCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID", mCArray.data(i + 1, col.C_ACC_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DR_AMT", Unformat_Money(mCArray.data(i + 1, col.C_DR_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CR_AMT", Unformat_Money(mCArray.data(i + 1, col.C_CR_AMT)), i) Then GoTo BEFORE_EXIT
   Next i
   
   If iMode = Add Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_TYPE", sREF_DOC_TYPE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EF_TYPE", sEF_TYPE) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A5_InsAdjJournal", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      txtJournalNo.Text = Trim$(SASDGetValue(gSaSc, rcode, "JOURNAL_NO"))
   Else: iMode = edit
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_NO", Trim$(txtJournalNo.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ID", mJOURNAL_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A5_UpdAdjJournal", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   DeleteData = False
    

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ID", mJOURNAL_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_NO", Trim$(txtJournalNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_DelAdjJournal", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData(col.C_COUNT) As String
      
   Dim sBUDGET_YEAR As String
   Dim sJOURNAL_NO As String
   Dim sType As String
   
   Dim dbl_DR_AMT As Double
   Dim dbl_CR_AMT As Double
   Dim strMoneyType As String
   Dim bFirst As Boolean
      
   LoadData = False
   
   mCArray.Clear
   
   sBUDGET_YEAR = txtYear.Text
   sJOURNAL_NO = txtJournalNo.Text
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_NO", sJOURNAL_NO) Then GoTo BEFORE_EXIT
         
   If Not modUtil.CallService(gSaSc, "A5_GetJournal", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   mJOURNAL_ID = SASDGetValue(gSaSc, rcode, "JOURNAL_ID")
   MskOrg.Text = Format_Org(SASDGetValue(gSaSc, rcode, "ORG_FULLCODE"))
   txtOrgName.Text = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   mORG_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   txtJournalNo.Text = SASDGetValue(gSaSc, rcode, "JOURNAL_NO")
   mskDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "JOURNAL_DATE"))
   cboOfficer.Text = SASDGetValue(gSaSc, rcode, "JOURNALIST_NAME")
   txtPosition.Text = SASDGetValue(gSaSc, rcode, "JOURNALIST_POS")
   txtDetail.Text = SASDGetValue(gSaSc, rcode, "JOURNAL_DESCRIPTION")
   gRefDocType = SASDGetValue(gSaSc, rcode, "REF_DOC_TYPE")
   txtType.Text = SASDGetValue(gSaSc, rcode, "JR_DOC_TYPE_DESC")
   txtAccountID.Text = SASDGetValue(gSaSc, rcode, "REF_DOC_NO")
   txtDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "REF_DOC_DATE"))
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   gJournalFlag = SASDGetValue(gSaSc, rcode, "JOURNAL_FLAG")
   sType = SASDGetValue(gSaSc, rcode, "ADJ_SEQ_NO")
   Select Case gJournalFlag
      Case "N"
         cboType.listindex = 0
      Case "A"
         cboType.listindex = 1
   End Select
   
   If gJournalFlag = "A" And sType = "1" Then
        optAdjSeqNo(0).value = True
        optAdjSeqNo(1).value = False
   ElseIf gJournalFlag = "A" And sType = "2" Then
        optAdjSeqNo(0).value = False
        optAdjSeqNo(1).value = True
   Else
        optAdjSeqNo(0).value = False
        optAdjSeqNo(1).value = False
   End If

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, col.C_COUNT, rcode)
   Call cls.SetValue(col.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(col.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(col.C_DR_AMT, "DR_AMT")
   Call cls.SetValue(col.C_CR_AMT, "CR_AMT")
   Call cls.SetValue(col.C_ACC_ID, "ACC_ID")

   For i = 0 To RowCount - 1
      bFirst = True
      pData(col.C_ACC_NAME) = cls.GetValue(col.C_ACC_NAME)
      pData(col.C_ACC_CODE) = cls.GetValue(col.C_ACC_CODE)
      pData(col.C_DR_AMT) = cls.GetValue(col.C_DR_AMT)
      pData(col.C_CR_AMT) = cls.GetValue(col.C_CR_AMT)
      pData(col.C_ACC_ID) = cls.GetValue(col.C_ACC_ID)
      
      If val(pData(col.C_DR_AMT)) <> 0 Then
         If strMoneyType = "D" Then
            bFirst = False
         End If
         dbl_DR_AMT = dbl_DR_AMT + val(pData(col.C_DR_AMT))
         strMoneyType = "D"
      End If
      
      If val(pData(col.C_CR_AMT)) <> 0 Then
         If strMoneyType = "C" Then
            bFirst = False
         End If
         dbl_CR_AMT = dbl_CR_AMT + val(pData(col.C_CR_AMT))
         strMoneyType = "C"
      End If
      
      pData(col.C_DR_AMT) = Format_Money(pData(col.C_DR_AMT))
      pData(col.C_CR_AMT) = Format_Money(pData(col.C_CR_AMT))
      
      pData(col.C_ACC_NAME_G) = Format_Cr_Dr(pData(col.C_ACC_NAME), strMoneyType, bFirst)
      
      mCArray.Add pData
   Next i
   
   txtCredit.Text = Format_Money(str(dbl_CR_AMT))
   txtDebit.Text = Format_Money(str(dbl_DR_AMT))
   
   LoadData = True

BEFORE_EXIT:
   Set cls = Nothing
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต", 3, jgexAlignRight)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(col.C_COUNT)
   
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboOfficer_Change()
On Error GoTo ErrHandle

   txtPosition.Text = cboOfficer.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficer_Click()
On Error GoTo ErrHandle

   txtPosition.Text = cboOfficer.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
On Error GoTo ErrHandle

   If cboType.listindex = 1 Then
        optAdjSeqNo(0).Visible = True
        optAdjSeqNo(1).Visible = True
   Else
        optAdjSeqNo(0).Visible = False
        optAdjSeqNo(1).Visible = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   mORG_ID = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   Call ClearField
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   iMode = Add
   Call SetModeLocal(iMode)

   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function AddDetail() As Boolean
On Error GoTo ErrHandle

   Dim pData(col.C_COUNT) As String
   Dim i As Long
   Dim sAcc_code As String
   Dim sAcc_name As String
   
   Dim dbl_DR_AMT As Double
   Dim dbl_CR_AMT As Double
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtAccountName.Text = "" And txtAccountCode.Text <> "" Then
      If Not GetAccountLookup(Trim$(txtYear.Text), Trim$(txtAccountCode.Text), mAcc_id, sAcc_code, sAcc_name) Then
         mLock.UnlockUI
         If txtAccountCode.Visible And txtAccountCode.Enabled Then txtAccountCode.SetFocus
         GoTo BEFORE_EXIT
      Else
         txtAccountCode.tag = mAcc_id
         txtAccountCode.Text = sAcc_code
         txtAccountName.Text = sAcc_name
      End If
   End If
   
   If txtAccountCode.tag = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAccount.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccountCode.Visible And txtAccountCode.Enabled Then txtAccountCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtAmount.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmount.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmount.Visible And txtAmount.Enabled Then txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If CDbl(txtAmount.Text) <= 0 Then
      MsgBox "กรุณาใส่จำนวนเงินมากกว่าศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAmount.Visible And txtAmount.Enabled Then txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   pData(col.C_ACC_ID) = txtAccountCode.tag
   pData(col.C_ACC_CODE) = txtAccountCode.Text
   pData(col.C_ACC_NAME_G) = txtAccountName.Text
   pData(col.C_ACC_NAME) = txtAccountName.Text
   
   If optDebit.value Then
      pData(col.C_DR_AMT) = txtAmount.Text
      pData(col.C_CR_AMT) = "-"
   ElseIf optCredit.value Then
      pData(col.C_DR_AMT) = "-"
      pData(col.C_CR_AMT) = txtAmount.Text
   End If
   
   mCArray.Add pData
   Call QueryCrDr
   
   For i = 0 To mCArray.ItemCount - 1
      If mCArray(i + 1, col.C_DR_AMT) <> "-" Then
         dbl_DR_AMT = dbl_DR_AMT + val(Unformat_Money(mCArray(i + 1, col.C_DR_AMT)))
      End If
      
      If mCArray(i + 1, col.C_CR_AMT) <> "-" Then
         dbl_CR_AMT = dbl_CR_AMT + val(Unformat_Money(mCArray(i + 1, col.C_CR_AMT)))
      End If
   Next i
   
   txtCredit.Text = Format_Money(str(dbl_CR_AMT))
   txtDebit.Text = Format_Money(str(dbl_DR_AMT))
   If grdData.RowCount > O Then
      cmdEditList.Enabled = True
      cmdDeleteList.Enabled = True
   Else
      cmdEditList.Enabled = False
      cmdDeleteList.Enabled = False
   End If
   
   AddDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDetail")
   Err.Raise gErrhandler.LastErrNo, "AddDetail", gErrhandler.LastErrMsg
End Function

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle
   
   Call ClearDetail
   Call SetButtonDetail(Add)
   mLock.UnlockUI
   If optDebit.Visible And optDebit.Enabled Then optDebit.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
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


   If iMode = Add Then
      Call ClearField
      iMode = Initial
      If grdData.RowCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
   ElseIf iMode = edit Then
      Call LoadData
      iMode = Ready
   End If
   
   Call SetModeLocal(iMode)
      

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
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

   Call ClearDetail
   If grdData.RowCount > 0 Then
      Call SetButtonDetail(Ready)
   Else
      Call SetButtonDetail(Initial)
   End If
   Call FocusGrid
   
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
   Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
 
   Call ClearField
   iMode = Initial
 
   Call SetModeLocal(iMode)
      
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

   Dim i As Long
   Dim dbl_DR_AMT As Double
   Dim dbl_CR_AMT As Double
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดการลงบัญชี"), vbDefaultButton2 + vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Remove (grdData.row)
   mCGridEX.Rebind
   For i = 0 To mCArray.ItemCount - 1
      If mCArray(i + 1, col.C_DR_AMT) <> "-" Then
         dbl_DR_AMT = dbl_DR_AMT + val(Unformat_Money(mCArray(i + 1, col.C_DR_AMT)))
      End If
      
      If mCArray(i + 1, col.C_CR_AMT) <> "-" Then
         dbl_CR_AMT = dbl_CR_AMT + val(Unformat_Money(mCArray(i + 1, col.C_CR_AMT)))
      End If
   Next i
   
   Call QueryCrDr
   
   txtCredit.Text = Format_Money(str(dbl_CR_AMT))
   txtDebit.Text = Format_Money(str(dbl_DR_AMT))

   
   If grdData.RowCount > 0 Then
      cmdEditList.Enabled = True
      cmdDeleteList.Enabled = True
      Call SetButtonDetail(Ready)
      txtYear.Locked = True
   Else
      cmdEditList.Enabled = False
      cmdDeleteList.Enabled = False
      Call SetButtonDetail(Initial)
      If iMode = Add Then
         txtYear.Locked = False
      End If
   End If
   
   Call ClearDetail
   Call SetFocusGrid
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   
   Call SetModeLocal(iMode)
     
   If cboType.Visible And cboType.Enabled Then cboType.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function EditDetail() As Boolean
On Error GoTo ErrHandle


   Dim sAcc_code As String
   Dim sAcc_name As String
   
   Dim i As Long
   Dim dbl_DR_AMT As Double
   Dim dbl_CR_AMT As Double
   If Not mLock.LockUI Then
      Exit Function
   End If


   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtAccountName.Text = "" And txtAccountCode.Text <> "" Then
      If Not GetAccountLookup(Trim$(txtYear.Text), Trim$(txtAccountCode.Text), mAcc_id, sAcc_code, sAcc_name) Then
         mLock.UnlockUI
         If txtAccountCode.Visible And txtAccountCode.Enabled Then txtAccountCode.SetFocus
         GoTo BEFORE_EXIT
      Else
         txtAccountCode.Text = sAcc_code
         txtAccountName.Text = sAcc_name
         txtAccountCode.tag = mAcc_id
      End If
   End If
   
   If txtAccountCode.tag = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAccount.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccountCode.Visible And txtAccountCode.Enabled Then txtAccountCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtAmount.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmount.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmount.Visible And txtAmount.Enabled Then txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If CDbl(txtAmount.Text) <= 0 Then
      MsgBox "กรุณาใส่จำนวนเงินมากกว่าศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAmount.Visible And txtAmount.Enabled Then txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   mCArray(grdData.row, col.C_ACC_ID) = txtAccountCode.tag
   mCArray(grdData.row, col.C_ACC_CODE) = txtAccountCode.Text
   mCArray(grdData.row, col.C_ACC_NAME_G) = txtAccountName.Text
   mCArray(grdData.row, col.C_ACC_NAME) = txtAccountName.Text
   
   If optDebit.value Then
      mCArray(grdData.row, col.C_DR_AMT) = txtAmount.Text
      mCArray(grdData.row, col.C_CR_AMT) = "-"
   ElseIf optCredit.value Then
      mCArray(grdData.row, col.C_DR_AMT) = "-"
      mCArray(grdData.row, col.C_CR_AMT) = txtAmount.Text
   End If
   
   Call QueryCrDr(grdData.row)
   
'   mCGridEX.RefreshRowIndex (grdData.row)
   For i = 0 To mCArray.ItemCount - 1
      If mCArray(i + 1, col.C_DR_AMT) <> "-" Then
         dbl_DR_AMT = dbl_DR_AMT + val(Unformat_Money(mCArray(i + 1, col.C_DR_AMT)))
      End If
      
      If mCArray(i + 1, col.C_CR_AMT) <> "-" Then
         dbl_CR_AMT = dbl_CR_AMT + val(Unformat_Money(mCArray(i + 1, col.C_CR_AMT)))
      End If
   Next i
   
   txtCredit.Text = Format_Money(str(dbl_CR_AMT))
   txtDebit.Text = Format_Money(str(dbl_DR_AMT))

   EditDetail = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "EditDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle
   
   If Not EditDetail Then GoTo BEFORE_EXIT

'   Call SetButtonDetail(edit)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg
   Call OnCmdOrgClick(MskOrg, txtOrgName, cls)
   mORG_ID = cls.ORG_ID
   
BEFORE_EXIT:
   Set cls = Nothing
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   If Not LoadData Then
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Call SetModeLocal(iMode)
   

   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not AddDetail Then GoTo BEFORE_EXIT
   
   grdData.row = grdData.RowCount
   Call ClearDetail
   mLock.UnlockUI
   If optDebit.Enabled Then optDebit.SetFocus
   If grdData.RowCount > 0 Then
      txtYear.Locked = True
   Else
      If iMode = Add Then
         txtYear.Locked = False
      End If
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocID.tag = "SEARCH"
   cmdAdjust.tag = "ADJUST"
   
   Call InitForm_Style(Me, True, True)
   
   
   cboType.Clear
   cboType.AddItem "ลงบัญชีรายวัน"
   cboType.AddItem "ลงบัญชีเพื่อปรับปรุงงบ"
   Call initGrid
   Call SetTabindex
   cboOfficer.Clone = gCboOfficer
   cboOfficer.LockLevel = cbsOffice

   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mORG_ID = gUser.ORG_ID
      
   optAdjSeqNo(0).value = True
   optAdjSeqNo(1).value = False
         
   If bFrom513 Then
      txtYear.Text = mBudgetYear
      txtJournalNo.Text = mJournalNO
      If Not LoadData Then
         iMode = Initial
      Else
         iMode = edit
      End If
   Else
      txtYear.Text = gUser.Default_Budget_Year
      iMode = Initial
   End If
   Call SetModeLocal(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If MskOrg.Visible And MskOrg.Enabled Then
      MskOrg.SetFocus
   ElseIf txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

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

Private Sub cmdDocID_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS510s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS510s
   frm.gOPTION_STATUS = True
   If Len(txtYear.Text) = 4 Then
      frm.P_LET_BUDGET_YEAR = txtYear.Text
   End If
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      txtYear.Text = frm.P_BUDGET_YEAR
      txtJournalNo.Text = frm.P_JOURNAL_NO
      MskOrg.Text = frm.P_ORG_CODE
      txtOrgName.Text = frm.P_ORG_NAME
      mORG_ID = frm.P_ORG_ID
      If Not LoadData Then
         Call ClearField
         iMode = Initial
      Else
         If (gUser.ORG_ID <> mORG_ID) Or (gUser.ORG_CENTER = "N" And gRefDocType <> "A500") Then
            iMode = Initial
         Else
            iMode = Ready
         End If
      End If
   End If
   
   Unload frm
   
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
   
   Call SetModeLocal(iMode)

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmACCS522
   frm.gOPTION_STATUS = True
   frm.BUDGET_YEAR = Trim$(txtYear.Text)
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      txtAccountCode.Text = frm.gAcc_code
      txtAccountName.Text = frm.gAcc_name
      mAcc_id = frm.gAcc_id
      txtAccountCode.tag = mAcc_id
   End If

   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS510s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS510s
   frm.gOPTION_STATUS = True
   If Len(txtYear.Text) = 4 Then
      frm.P_LET_BUDGET_YEAR = txtYear.Text
   End If
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      txtYear.Text = frm.P_BUDGET_YEAR
      txtJournalNo.Text = frm.P_JOURNAL_NO
      MskOrg.Text = frm.P_ORG_CODE
      txtOrgName.Text = frm.P_ORG_NAME
      mORG_ID = frm.P_ORG_ID
      If Not LoadData Then
         Call ClearField
         iMode = Initial
      Else
         If (gUser.ORG_ID <> mORG_ID) Or (gUser.ORG_CENTER = "N" And gRefDocType <> "A500") Then
            iMode = Initial
         Else
            iMode = Ready
         End If
      End If
   End If
   
   Unload frm
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
   
   Call SetModeLocal(iMode)

BEFORE_EXIT:
   Set frm = Nothing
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   cmdExit.Enabled = False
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

Private Sub FocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   Dim sCR_AMT As String
   Dim sDR_AMT As String
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row
   sCR_AMT = mCArray.data(i, col.C_CR_AMT)
   sDR_AMT = mCArray.data(i, col.C_DR_AMT)
   
   If sCR_AMT <> "-" Then
      optCredit.value = True
      txtAmount.Text = sCR_AMT
   End If
   
   If sDR_AMT <> "-" Then
      optDebit.value = True
      txtAmount.Text = sDR_AMT
   End If

   txtAccountCode.Text = mCArray.data(i, col.C_ACC_CODE)
   txtAccountCode.tag = mCArray.data(i, col.C_ACC_ID)
   txtAccountName.Text = mCArray.data(i, col.C_ACC_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   Call ClearData
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskOrg)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrg) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskOrg.Text = cls.ORG_FULLCODE
      txtOrgName.Text = cls.ORG_NAME
      mORG_ID = cls.ORG_ID
   End If

BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_Change()
On Error GoTo ErrHandle

   txtAccountName.Text = ""
   mAcc_id = ""
   txtAccountCode.tag = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAccountCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim sAcc_code As String
   Dim sAcc_name As String
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not GetAccountLookup(Trim$(txtYear.Text), Trim$(txtAccountCode.Text), mAcc_id, sAcc_code, sAcc_name) Then
      mLock.UnlockUI
      If txtAccountCode.Visible And txtAccountCode.Enabled Then txtAccountCode.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtAccountCode.Text = sAcc_code
      txtAccountName.Text = sAcc_name
      txtAccountCode.tag = mAcc_id
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmount_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtAmount)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDetail_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDetail)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDetail_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJournalNo_Change()
On Error GoTo ErrHandle
   
   Call ClearData
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

   iMode = Initial
   Call SetModeLocal(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJournalNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJournalNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtJournalNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJournalNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJournalNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If txtJournalNo.Text = "" Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not LoadData Then
      Call ClearField
      iMode = Initial
   Else
      If (gUser.ORG_ID <> mORG_ID) Or (gUser.ORG_CENTER = "N" And gRefDocType <> "A500") Then
         iMode = Initial
      Else
         iMode = Ready
      End If
   End If
   mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
   Call SetModeLocal(iMode)
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtJournalNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPosition)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If iMode <> Ready Then
      If iMode = Add Then
         txtAccountCode.Text = ""
      End If
      GoTo BEFORE_EXIT
   End If
   Call ClearData
   txtJournalNo.Text = ""
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   iMode = Initial
   Call SetModeLocal(iMode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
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

Private Sub SetButtonDetail(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If sMode = Ready And mCArray.ItemCount <= 0 Then sMode = Initial
   
   Select Case sMode
      Case Initial, Accept
         cmdEditList.Visible = False
         cmdDeleteList.Visible = False
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False
         
         cmdEditList.Enabled = False
         cmdDeleteList.Enabled = False
         cmdSaveDetail.Enabled = False
         cmdCancelDetail.Enabled = False
         If sMode = Accept Then
            cmdAddList.Visible = False
            cmdAddList.Enabled = False
         Else
            cmdAddList.Visible = True
            cmdAddList.Enabled = True
         End If
         grdData.Enabled = True
         Call SetControlDetail(False)
         
      Case edit, Add
         cmdDeleteList.Visible = False
         
         cmdSaveDetail.Visible = True
         cmdCancelDetail.Visible = True
         cmdSaveDetail.Enabled = True
         cmdCancelDetail.Enabled = True
         
         If sMode = Add Then
            cmdAddList.Visible = True
            cmdAddList.Enabled = False
            cmdEditList.Visible = False
         Else
            cmdAddList.Visible = False
            cmdEditList.Visible = True
            cmdEditList.Enabled = False
         End If
         grdData.Enabled = False
         Call SetControlDetail(True)
      Case Ready
         cmdEditList.Visible = True
         cmdDeleteList.Visible = True
         cmdDeleteList.Enabled = True
         cmdEditList.Enabled = True
         cmdCancelDetail.Enabled = True
         cmdAddList.Visible = True
         cmdAddList.Enabled = True
   
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False
         cmdCancelDetail.Enabled = False
         cmdSaveDetail.Enabled = False
         grdData.Enabled = True
         Call SetControlDetail(True)
   End Select
   iModeDetail = sMode
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButtonDetail", gErrhandler.LastErrMsg
End Sub

Private Sub QueryCrDr(Optional ByVal editRow As Long = 0)
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim sFlag As String
   Dim bFirst As Boolean
   Dim findRow As Long
   Dim pData(col.C_COUNT) As String
   
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   
   Call tmpArray.Init(col.C_COUNT)
   
   Call CloneMarray(mCArray, tmpArray)
   
   mCArray.Clear
   
   For i = 1 To tmpArray.ItemCount
      If val(Unformat_Money(tmpArray(i, col.C_DR_AMT))) <> 0 Then
         If sFlag <> "D" Then
            sFlag = "D"
            bFirst = True
         Else
            bFirst = False
         End If
         pData(col.C_ACC_CODE) = tmpArray(i, col.C_ACC_CODE)
         pData(col.C_ACC_ID) = tmpArray(i, col.C_ACC_ID)
         pData(col.C_ACC_NAME) = tmpArray(i, col.C_ACC_NAME)
         pData(col.C_CR_AMT) = tmpArray(i, col.C_CR_AMT)
         pData(col.C_DR_AMT) = tmpArray(i, col.C_DR_AMT)
         pData(col.C_ACC_NAME_G) = Format_Cr_Dr(pData(col.C_ACC_NAME), sFlag, bFirst)
         
         mCArray.Add pData
         
         If i = editRow Then
            findRow = mCArray.ItemCount
         End If
      End If
   Next i
      
   For i = 1 To tmpArray.ItemCount
      If val(Unformat_Money(tmpArray(i, col.C_CR_AMT))) <> 0 Then
         If sFlag <> "C" Then
            sFlag = "C"
            bFirst = True
         Else
            bFirst = False
         End If
         pData(col.C_ACC_CODE) = tmpArray(i, col.C_ACC_CODE)
         pData(col.C_ACC_ID) = tmpArray(i, col.C_ACC_ID)
         pData(col.C_ACC_NAME) = tmpArray(i, col.C_ACC_NAME)
         pData(col.C_CR_AMT) = tmpArray(i, col.C_CR_AMT)
         pData(col.C_DR_AMT) = tmpArray(i, col.C_DR_AMT)
         pData(col.C_ACC_NAME_G) = Format_Cr_Dr(pData(col.C_ACC_NAME), sFlag, bFirst)
         
         mCArray.Add pData
         
         If i = editRow Then
            findRow = mCArray.ItemCount
         End If
      End If
   Next i
   
   mCGridEX.Rebind
   
   If findRow > 0 Then
      grdData.row = findRow
   End If
   
BEFORE_EXIT:
   Set tmpArray = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "QueryCrDr")
   Err.Raise gErrhandler.LastErrNo, "QueryCrDr", gErrhandler.LastErrMsg
End Sub


