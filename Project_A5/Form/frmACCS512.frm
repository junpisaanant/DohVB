VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS512 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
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
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   46
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4170
      TabIndex        =   15
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   9
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   7
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม "
      Height          =   375
      Left            =   30
      TabIndex        =   6
      Top             =   6645
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6620
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11700
      Begin EMS.SmartTextBox txtRecoderPos 
         Height          =   315
         Left            =   2175
         TabIndex        =   48
         Top             =   1800
         Width           =   3510
         _ExtentX        =   6191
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
      Begin EMS.ComboSelect cboRecorderName 
         Height          =   315
         Left            =   2160
         TabIndex        =   51
         Top             =   1440
         Width           =   3510
         _ExtentX        =   6191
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
      Begin EMS.SmartTextBox txtBookBankName 
         Height          =   315
         Left            =   2160
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   675
         Width           =   4800
         _ExtentX        =   8467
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
      Begin EMS.SmartTextBox txtGfmis 
         Height          =   315
         Left            =   9435
         TabIndex        =   36
         Top             =   1050
         Width           =   1500
         _ExtentX        =   2646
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
      Begin EMS.SmartTextBox txtAmt 
         Height          =   315
         Left            =   9435
         TabIndex        =   24
         Top             =   675
         Width           =   1500
         _ExtentX        =   2646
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   10560
         Style           =   1  'Graphical
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3260
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   300
         Width           =   3700
         _ExtentX        =   6535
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
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   320
         Left            =   2860
         TabIndex        =   17
         Top             =   300
         Width           =   375
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดรายการที่บวก / หัก ระหว่างงวด"
         Height          =   3795
         Left            =   180
         TabIndex        =   10
         Top             =   2295
         Width           =   11300
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   345
            Left            =   9495
            TabIndex        =   33
            Top             =   2310
            Width           =   1500
         End
         Begin VB.OptionButton optEx 
            BackColor       =   &H00E8EFE0&
            Caption         =   "หัก"
            Height          =   315
            Left            =   2480
            TabIndex        =   43
            Top             =   2235
            Width           =   680
         End
         Begin VB.OptionButton optRv 
            BackColor       =   &H00E8EFE0&
            Caption         =   "บวก"
            Height          =   315
            Left            =   1675
            TabIndex        =   42
            Top             =   2235
            Value           =   -1  'True
            Width           =   680
         End
         Begin EMS.SmartTextBox txtMoney 
            Height          =   315
            Left            =   1680
            TabIndex        =   31
            Top             =   3330
            Width           =   1800
            _ExtentX        =   3175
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
         Begin EMS.SmartTextBox txtRemask 
            Height          =   630
            Left            =   1680
            TabIndex        =   29
            Top             =   2670
            Width           =   7500
            _ExtentX        =   13229
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   250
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
         Begin GridEX20.GridEX grdData 
            Height          =   1965
            Left            =   120
            TabIndex        =   26
            Top             =   270
            Width           =   11025
            _ExtentX        =   19447
            _ExtentY        =   3466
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
            FormatStyle(1)  =   "frmACCS512.frx":0000
            FormatStyle(2)  =   "frmACCS512.frx":015C
            FormatStyle(3)  =   "frmACCS512.frx":020C
            FormatStyle(4)  =   "frmACCS512.frx":02C0
            FormatStyle(5)  =   "frmACCS512.frx":0398
            FormatStyle(6)  =   "frmACCS512.frx":0450
            FormatStyle(7)  =   "frmACCS512.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS512.frx":0550
         End
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   345
            Left            =   9495
            TabIndex        =   47
            Top             =   2700
            Width           =   1500
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   345
            Left            =   9495
            TabIndex        =   52
            Top             =   2700
            Width           =   1500
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   345
            Left            =   9495
            TabIndex        =   53
            Top             =   3090
            Width           =   1500
         End
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   345
            Left            =   9495
            TabIndex        =   34
            Top             =   3090
            Width           =   1500
         End
         Begin VB.Label lblBaht 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            Height          =   195
            Left            =   3540
            TabIndex        =   32
            Top             =   3390
            Width           =   285
         End
         Begin VB.Label lblMoney 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   810
            TabIndex        =   30
            Top             =   3390
            Width           =   765
         End
         Begin VB.Label lblRemask 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายละเอียดรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   240
            TabIndex        =   28
            Top             =   2700
            Width           =   1350
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ประเภทรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   27
            Top             =   2295
            Width           =   1095
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   1
         Top             =   6060
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9430
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   120
            Width           =   1900
            _ExtentX        =   3360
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
            Left            =   6300
            TabIndex        =   12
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
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   120
            Width           =   1900
            _ExtentX        =   3360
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
            TabIndex        =   14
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
            Left            =   5580
            TabIndex        =   5
            Top             =   130
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8440
            TabIndex        =   4
            Top             =   130
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   3
            Top             =   130
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   80
            TabIndex        =   2
            Top             =   130
            Width           =   435
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Left            =   9435
         TabIndex        =   22
         Top             =   300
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   3540
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   1050
         Width           =   600
         _ExtentX        =   1058
         _ExtentY        =   556
         Alignment       =   2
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
      Begin MSMask.MaskEdBox MskOrg 
         Height          =   315
         Left            =   2160
         TabIndex        =   44
         Top             =   300
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMonth 
         Height          =   315
         Left            =   2160
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   1050
         Width           =   1080
         _ExtentX        =   1905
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
      Begin EMS.SmartTextBox txtBalance 
         Height          =   315
         Left            =   9435
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   1440
         Width           =   1500
         _ExtentX        =   2646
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
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Left            =   11010
         TabIndex        =   57
         Top             =   1500
         Width           =   285
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยอดคงเหลือสุทธิ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8235
         TabIndex        =   55
         Top             =   1470
         Width           =   1125
      End
      Begin VB.Label lblPos 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่งผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   915
         TabIndex        =   50
         Top             =   1860
         Width           =   1140
      End
      Begin VB.Label lblName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1320
         TabIndex        =   49
         Top             =   1500
         Width           =   735
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "/"
         Height          =   195
         Left            =   3345
         TabIndex        =   41
         Top             =   1095
         Width           =   75
      End
      Begin VB.Label lblAccountName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อสมุดบัญชี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1215
         TabIndex        =   38
         Top             =   705
         Width           =   840
      End
      Begin VB.Label Label14 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   315
         Left            =   11010
         TabIndex        =   37
         Top             =   1095
         Width           =   495
      End
      Begin VB.Label lblGfmis 
         BackColor       =   &H80000014&
         Caption         =   "ผลต่างของเงินฝากในระบบ GFMIS กับบัญชีแยกประเภท"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5460
         TabIndex        =   35
         Top             =   1095
         Width           =   3900
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Left            =   11010
         TabIndex        =   25
         Top             =   705
         Width           =   285
      End
      Begin VB.Label lblAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยอดคงเหลือตามสมุดบัญชีเงินฝาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7020
         TabIndex        =   23
         Top             =   705
         Width           =   2325
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยอดคงเหลือ ณ วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7965
         TabIndex        =   20
         Top             =   315
         Width           =   1380
      End
      Begin VB.Label lblMonth 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยอดคงเหลือประจำเดือน / ปี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   1090
         Width           =   1935
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1365
         TabIndex        =   16
         Top             =   320
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   8
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   45
      Top             =   6645
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS512"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS512"
Private Const SCREEN_ID = "ACCS512"
Private Const TITLE_NAME = "การบันทึกยอดคงเหลือของบัญชีเงินฝากคลัง"

Private Const OPTION_TYPE = "A"
Private Const RV_TYPE = "A"
Private Const EX_TYPE = "S"
Private Enum COL
   C_TYPE = 0
   C_ADD_SUB_LIST
   C_MONEY_AMT
   C_PARTICULAR_TYPE
   C_BB_REMAIN_D_ID
   C_BB_REMAIN_ID
   C_COUNT
End Enum
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mLock As clsLockUI
Private mClsOrg As clsOrg
Private iMode As Enum_ScrMode

Private iMode_detail As Enum_ScrMode
Private sORG_ID As String
Private sOrg_Code As String
Private sORG_NAME As String
Private mTmpBB_MONTH As String
Private mTmpBB_YEAR As String
Private mTmpBUDGET_YEAR As String
Private mBB_MONTH As String
Private mBB_YEAR As String
Private mBB_REMAIN_ID As String
Private mBANK_TRANS_ID As String
Private mBOOK_BANK_ID As String
Private bS513 As Boolean
Private bLoadCOmplete As Boolean

Private mBB_NAME As String
Public Property Let BB_NAME(val As String)
   mBB_NAME = val
End Property

Public Property Let BB_ID(val As String)
   mBOOK_BANK_ID = val
End Property
Public Property Let BB_MONTH(val As String)
   mBB_MONTH = val
   mTmpBB_MONTH = val
End Property
Public Property Let BB_YEAR(val As String)
   mBB_YEAR = val
   mTmpBB_YEAR = val
End Property
Public Property Let S513(value As Boolean)
   bS513 = value
End Property

Public Property Let budgetYear(val As String)
   mTmpBUDGET_YEAR = val
End Property
Public Property Get LOAD_COMPLETE() As Boolean
   LOAD_COMPLETE = bLoadCOmplete
End Property


Private Sub DoExit()
On Error GoTo ErrHandle
      
   cmdExit.Enabled = False
   Dim frm As frmACCS513_1
   Set frm = frmACCS513_1
   
   If bS513 Then
      frm.MM_MONTH = mTmpBB_MONTH
      frm.MM_YEAR = mTmpBB_YEAR
      frm.BUDGET_YEAR = mTmpBUDGET_YEAR
      Load frm
      Call Openform_Child(frm)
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
   
   cboRecorderName.Text = ""
   mskDate.Text = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   Dim sMoney_type As String
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row
   
   sMoney_type = mCArray.DATA(i, COL.C_PARTICULAR_TYPE)
   Select Case sMoney_type
      Case RV_TYPE
         optRv.value = True
      Case EX_TYPE
         optEx.value = True
   End Select

   txtRemask.Text = mCArray.DATA(i, COL.C_ADD_SUB_LIST)
   txtMoney.Text = mCArray.DATA(i, COL.C_MONEY_AMT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub
Private Sub EnabledDetail(value As Boolean)
On Error GoTo ErrHandle

   optRv.Enabled = value
   optEx.Enabled = value
   txtRemask.Locked = Not value
   txtMoney.Locked = Not value
   grdData.Enabled = Not value
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledDetail")
   Err.Raise gErrhandler.LastErrNo, "EnabledDetail", gErrhandler.LastErrMsg
End Sub
Private Sub SetButtonDetail(mode As Enum_ScrMode)
On Error GoTo ErrHandle
      
   If mode = Ready And mCArray.ItemCount <= 0 Then mode = Initial
   
   Select Case mode
      Case Accept, Initial
      
         cmdEditList.Visible = False
         cmdDeleteList.Visible = False
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False
         
         If mode = Initial Then
            cmdAddList.Enabled = True
            cmdAddList.Visible = True
         Else
            cmdAddList.Visible = False
         End If
         Call EnabledDetail(False)
      Case Add
         cmdDeleteList.Visible = False
         cmdSaveDetail.Visible = True
         cmdCancelDetail.Visible = True
         If mode = Add Then
            cmdEditList.Visible = False
            cmdAddList.Visible = True
            cmdAddList.Enabled = False
         Else
            cmdAddList.Visible = False
            cmdEditList.Visible = True
            cmdEditList.Enabled = False
            cmdEditList.Top = cmdAddList.Top
         End If
         
         Call EnabledDetail(True)
      Case Ready
         cmdAddList.Enabled = True
         cmdAddList.Visible = True
         cmdEditList.Enabled = True
         cmdEditList.Visible = True
         cmdDeleteList.Visible = True
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False
         cmdEditList.Top = cmdSaveDetail.Top
         If grdData.rowCount > 0 Then
            Call EnabledDetail(True)
            grdData.Enabled = True
         Else
            Call EnabledDetail(False)
         End If
   End Select
   
   iMode_detail = mode
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButtonDetail", gErrhandler.LastErrMsg
End Sub
Private Sub SetLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

'--------------------SET COMMAND------------------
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
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         If gUser.ORG_CENTER = "Y" Then
            MskOrg.Enabled = True
            cmdOrg.Enabled = True
         Else
            MskOrg.Enabled = False
            cmdOrg.Enabled = False
         End If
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
         MskOrg.Enabled = False
         cmdOrg.Enabled = False
      Case edit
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
         MskOrg.Enabled = False
         cmdOrg.Enabled = False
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
         
         If sORG_ID = gUser.ORG_ID Then
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         Else
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         End If
         
   End Select
   
'--------------------SET CONTROL------------------
   Select Case mode
      Case Initial
         mskDate.Enabled = False
         cmdDate.Enabled = False
         txtAmt.Locked = True
         txtGfmis.Locked = True
         cboRecorderName.Enabled = False
         txtRecoderPos.Locked = True
         grdData.Enabled = False
         Call SetButtonDetail(Accept)
      Case Add
         mskDate.Enabled = True
         cmdDate.Enabled = True
         txtAmt.Locked = False
         txtGfmis.Locked = False
         cboRecorderName.Enabled = True
         txtRecoderPos.Locked = False
         grdData.Enabled = True
         Call SetButtonDetail(Initial)
      Case edit
         mskDate.Enabled = True
         cmdDate.Enabled = True
         txtAmt.Locked = False
         txtGfmis.Locked = False
         cboRecorderName.Enabled = True
         txtRecoderPos.Locked = False
         grdData.Enabled = True
         If grdData.rowCount > 0 Then
            Call SetButtonDetail(Ready)
         Else
            Call SetButtonDetail(Initial)
         End If
      Case Ready
         mskDate.Enabled = False
         cmdDate.Enabled = False
         txtAmt.Locked = True
         txtGfmis.Locked = True
         cboRecorderName.Enabled = False
         txtRecoderPos.Locked = True
         grdData.Enabled = True
         Call SetButtonDetail(Accept)
   End Select


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   MskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   txtBookBankName.TabIndex = Index
   Index = Index + 1
   txtMonth.TabIndex = Index
   Index = Index + 1
   txtYear.TabIndex = Index
   Index = Index + 1
   cboRecorderName.TabIndex = Index
   Index = Index + 1
   txtRecoderPos.TabIndex = Index
   Index = Index + 1
   mskDate.TabIndex = Index
   Index = Index + 1
   cmdDate.TabIndex = Index
   Index = Index + 1
   txtAmt.TabIndex = Index
   Index = Index + 1
   txtGfmis.TabIndex = Index
   Index = Index + 1
   txtBalance.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   optRv.TabIndex = Index
   Index = Index + 1
   optEx.TabIndex = Index
   Index = Index + 1
   txtRemask.TabIndex = Index
   Index = Index + 1
   txtMoney.TabIndex = Index
   Index = Index + 1
   cmdAddList.TabIndex = Index
   Index = Index + 1
   cmdEditList.TabIndex = Index
   Index = Index + 1
   cmdDeleteList.TabIndex = Index
   Index = Index + 1
   cmdSaveDetail.TabIndex = Index
   Index = Index + 1
   cmdCancelDetail.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTabIndex")
   Err.Raise gErrhandler.LastErrNo, "setTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateBalance()
On Error GoTo ErrHandle

   Dim dbl_Balance As Double
   Dim i As Long
   
   If CDbl(Unformat_Money(txtAmt.Text)) <> 0 Then
      dbl_Balance = dbl_Balance + CDbl(txtAmt.Text)
   End If
   
   If CDbl(Unformat_Money(txtGfmis.Text)) <> 0 Then
      dbl_Balance = dbl_Balance - CDbl(txtGfmis.Text)
   End If
   
   If mCArray.ItemCount > 0 Then
      For i = 0 To mCArray.ItemCount - 1
         If mCArray(i + 1, COL.C_PARTICULAR_TYPE) = RV_TYPE Then
            dbl_Balance = dbl_Balance + CDbl(UnFormat_Number(mCArray(i + 1, COL.C_MONEY_AMT)))
         Else
            dbl_Balance = dbl_Balance - CDbl(UnFormat_Number(mCArray(i + 1, COL.C_MONEY_AMT)))
         End If
      Next i
   End If
      
   txtBalance.Text = Format_Money(str(dbl_Balance))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateBalance")
   Err.Raise gErrhandler.LastErrNo, "CalculateBalance", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim sMonthFromDate As String
   Dim sMonth As String
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer

   ValidateData = False
            
   If Not Validate_Date(mskDate.Text, True, , lblDate.Caption, , True) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If txtAmt.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmt.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmt.Visible And txtAmt.Enabled Then txtAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtGfmis.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblGfmis.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtGfmis.Visible And txtGfmis.Enabled Then txtGfmis.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboRecorderName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboRecorderName.Visible And cboRecorderName.Enabled Then cboRecorderName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtRecoderPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPos.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRecoderPos.Visible And txtRecoderPos.Enabled Then txtRecoderPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sMonthFromDate = Mid$(mskDate.Text, 4, 2) & Mid$(mskDate.Text, 7, 4)
   Call GetNumberFromTextMonth(txtMonth, sMonth)
   sMonth = sMonth & Trim$(txtYear.Text)
   
   If sMonthFromDate <> sMonth Then
      MsgBox "ข้อมูลยอดคงเหลือ ณ วันที่ ต้องอยู่ภายในเดือน/ปีที่บันทึกเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Call cls.AddCombo(cboRecorderName, False)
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
Private Function GetNumberFromTextMonth(txtMonth As SmartTextBox, outMonth As String)
On Error GoTo ErrHandle

   Select Case Trim$(txtMonth.Text)
      Case JANUARY
         outMonth = "01"
      Case FEBRUARY
         outMonth = "02"
      Case MARCH
         outMonth = "03"
      Case APRIL
         outMonth = "04"
      Case MAY
         outMonth = "05"
      Case JUNE
         outMonth = "06"
      Case JULY
         outMonth = "07"
      Case AUGUST
         outMonth = "08"
      Case SEPTEMBER
         outMonth = "09"
      Case OCTOBER
         outMonth = "10"
      Case NOVEMBER
         outMonth = "11"
      Case DECEMBER
         outMonth = "12"
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetNumberFromTextMonth")
   Err.Raise gErrhandler.LastErrNo, "GetNumberFromTextMonth", gErrhandler.LastErrMsg
End Function

Private Function GetMonthFromNum(inNumMonth As String, outMonth As SmartTextBox)
On Error GoTo ErrHandle

   Select Case inNumMonth
      Case "01"
         outMonth.Text = JANUARY
      Case "02"
         outMonth.Text = FEBRUARY
      Case "03"
         outMonth.Text = MARCH
      Case "04"
         outMonth.Text = APRIL
      Case "05"
         outMonth.Text = MAY
      Case "06"
         outMonth.Text = JUNE
      Case "07"
         outMonth.Text = JULY
      Case "08"
         outMonth.Text = AUGUST
      Case "09"
         outMonth.Text = SEPTEMBER
      Case "10"
         outMonth.Text = OCTOBER
      Case "11"
         outMonth.Text = NOVEMBER
      Case "12"
         outMonth.Text = DECEMBER
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMonthFromNum")
   Err.Raise gErrhandler.LastErrNo, "GetMonthFromNum", gErrhandler.LastErrMsg
End Function


Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData(COL.C_COUNT) As String
   Dim sMonth As String

   LoadData = False
   
   mCArray.Clear
   
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_ID", mBB_REMAIN_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OPTION_TYPE", OPTION_TYPE) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A5_GetBookBankRemain", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
         
   txtBookBankName.Text = SASDGetValue(gSaSc, rcode, "BOOK_BANK_NAME")
   sMonth = SASDGetValue(gSaSc, rcode, "BB_REMAIN_MONTH")
   Call GetMonthFromNum(sMonth, txtMonth)
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BB_REMAIN_YEAR")
   mskDate.Text = modDate.ThaiDate(SASDGetValue(gSaSc, rcode, "BB_REMAIN_DATE"))
   txtAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "BB_REMAIN_AMT"))
   txtBalance.Text = Format_Money(SASDGetValue(gSaSc, rcode, "BALANCE_AMT"))
   txtGfmis.Text = Format_Money(SASDGetValue(gSaSc, rcode, "DIF_GFMIS_AMT"))
   cboRecorderName.Text = SASDGetValue(gSaSc, rcode, "RECORDER_NAME")
   txtRecoderPos.Text = SASDGetValue(gSaSc, rcode, "RECORDER_POS")
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "R_DETAIL_COUNT"))
   If rowCount > 0 Then
      Call cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode)

      Call cls.SetValue(COL.C_PARTICULAR_TYPE, "PARTICULAR_TYPE")
      Call cls.SetValue(COL.C_ADD_SUB_LIST, "ADD_SUB_LIST")
      Call cls.SetValue(COL.C_MONEY_AMT, "MONEY_AMT")
      Call cls.SetValue(COL.C_BB_REMAIN_ID, "BB_REMAIN_ID")
      Call cls.SetValue(COL.C_BB_REMAIN_D_ID, "BB_REMAIN_D_ID")
      
      For i = 0 To rowCount - 1
         pData(COL.C_PARTICULAR_TYPE) = cls.GetValue(COL.C_PARTICULAR_TYPE)
         pData(COL.C_ADD_SUB_LIST) = cls.GetValue(COL.C_ADD_SUB_LIST)
         pData(COL.C_MONEY_AMT) = Format_Money(cls.GetValue(COL.C_MONEY_AMT))
         pData(COL.C_BB_REMAIN_ID) = cls.GetValue(COL.C_BB_REMAIN_ID)
         pData(COL.C_BB_REMAIN_D_ID) = cls.GetValue(COL.C_BB_REMAIN_D_ID)
         
         If pData(COL.C_PARTICULAR_TYPE) = RV_TYPE Then
            pData(COL.C_TYPE) = optRv.Caption
         ElseIf pData(COL.C_PARTICULAR_TYPE) = EX_TYPE Then
            pData(COL.C_TYPE) = optEx.Caption
         End If

         mCArray.Add pData
      Next i

   End If
   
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

Private Function LoadAddData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData(COL.C_COUNT) As String
   Dim sYear As String
   Dim sMonth As String
   Dim sYYYYMM As String
   bLoadCOmplete = False
   LoadAddData = False
   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_MONTH", mBB_MONTH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_YEAR", mBB_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mBOOK_BANK_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A5_LstRvBookBankRemain", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   sYYYYMM = Trim$(SASDGetValue(gSaSc, rcode, "YYYYMM"))
   txtYear.Text = val(Mid(sYYYYMM, 1, 4))
   sMonth = Mid(sYYYYMM, 5, 2)
   Call GetMonthFromNum(sMonth, txtMonth)
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "R_DETAIL_COUNT"))
   If rowCount > 0 Then
      Call cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode)

      Call cls.SetValue(COL.C_PARTICULAR_TYPE, "PARTICULAR_TYPE")
      Call cls.SetValue(COL.C_ADD_SUB_LIST, "ADD_SUB_LIST")
      Call cls.SetValue(COL.C_MONEY_AMT, "MONEY_AMT")
      Call cls.SetValue(COL.C_BB_REMAIN_ID, "BB_REMAIN_ID")
      Call cls.SetValue(COL.C_BB_REMAIN_D_ID, "BB_REMAIN_D_ID")
      
      For i = 0 To rowCount - 1
         pData(COL.C_PARTICULAR_TYPE) = cls.GetValue(COL.C_PARTICULAR_TYPE)
         pData(COL.C_ADD_SUB_LIST) = cls.GetValue(COL.C_ADD_SUB_LIST)
         pData(COL.C_MONEY_AMT) = Format_Money(cls.GetValue(COL.C_MONEY_AMT))
         pData(COL.C_BB_REMAIN_ID) = cls.GetValue(COL.C_BB_REMAIN_ID)
         pData(COL.C_BB_REMAIN_D_ID) = cls.GetValue(COL.C_BB_REMAIN_D_ID)
         
         If pData(COL.C_PARTICULAR_TYPE) = RV_TYPE Then
            pData(COL.C_TYPE) = optRv.Caption
         ElseIf pData(COL.C_PARTICULAR_TYPE) = EX_TYPE Then
            pData(COL.C_TYPE) = optEx.Caption
         End If

         mCArray.Add pData
      Next i

   End If
   bLoadCOmplete = True
   LoadAddData = True
   
   Call CalculateBalance

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadAddData")
   Err.Raise gErrhandler.LastErrNo, "LoadAddData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim i As Long
   Dim sMonth As String
   Dim sYear As String
   Dim sBB_Remain_Date As String
   Dim sAmt As String
   Dim sGfmis As String
   Dim sRecorderName As String
   Dim sRecorderPos As String
   Dim sRecordCount As Long
   Dim sBudgetYear As String
   Dim count As Long

   SaveData = False
   
   Call GetNumberFromTextMonth(txtMonth, sMonth)
   sYear = Trim$(txtYear.Text)
   sBB_Remain_Date = DateDMY2YMD(mskDate.Text)
   sAmt = Unformat_Money(txtAmt.Text)
   sGfmis = Unformat_Money(txtGfmis.Text)
   sRecorderName = cboRecorderName.Text
   sRecorderPos = txtRecoderPos.Text
   sRecordCount = grdData.rowCount
   sBudgetYear = GetBudgetYear(mskDate.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OPTION_TYPE", OPTION_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mBOOK_BANK_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_DATE", sBB_Remain_Date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_AMT", sAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_NAME", sRecorderName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", sRecorderPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", sRecordCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_MONTH", sMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIF_GFMIS_AMT", sGfmis) Then GoTo BEFORE_EXIT
   
   For i = 0 To grdData.rowCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "PARTICULAR_TYPE", mCArray.DATA(i + 1, COL.C_PARTICULAR_TYPE), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ADD_SUB_LIST", mCArray.DATA(i + 1, COL.C_ADD_SUB_LIST), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONEY_AMT", UnFormat_Number(mCArray.DATA(i + 1, COL.C_MONEY_AMT)), i) Then GoTo BEFORE_EXIT
   Next i
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A5_InsBookBankRemain", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      mBB_REMAIN_ID = Trim$(SASDGetValue(gSaSc, rcode, "BB_REMAIN_ID"))
   Else: iMode = edit
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_ID", mBB_REMAIN_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A5_UpdBookBankRemain", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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
   Dim Code As String

   DeleteData = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_ID", mBB_REMAIN_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_DelBookBankRemain", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายการ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)

   m_TotalWidth = 14
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(COL.C_COUNT)

   Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function OnCmdAddClick() As Boolean
On Error GoTo ErrHandle
   Dim frm As frmACCS511_1
   
   OnCmdAddClick = False
   
   iMode = Add
   
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   MskOrg.tag = gUser.ORG_ID
   sORG_ID = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   Call ClearField
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Set frm = New frmACCS511_1
   frm.gOPTION_STATUS = True
   frm.gSRH_OPTION = OPTION_TYPE
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mBOOK_BANK_ID = frm.gBOOK_BANK_ID
      txtBookBankName.Text = frm.gBOOK_BANK_NAME
      mBB_MONTH = frm.gMONTH
      mBB_YEAR = frm.gYEAR
   Else
      iMode = Initial
      Call SetLocalMode(iMode)
      GoTo BEFORE_EXIT
   End If
   Unload frm
   
   If LoadAddData Then
      iMode = Add
   Else
      txtBookBankName.Text = ""
      iMode = Initial
   End If
   
   Call SetLocalMode(iMode)
   
   OnCmdAddClick = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdAddClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdAddClick", gErrhandler.LastErrMsg
End Function

Private Sub cboRecorderName_Change()
On Error GoTo ErrHandle
   
   txtRecoderPos.Text = cboRecorderName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecorderName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecorderName_Click()
On Error GoTo ErrHandle

   txtRecoderPos.Text = cboRecorderName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecorderName_Click")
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
   
   If Not OnCmdAddClick Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.rowCount > 0 Then
      Call EnabledDetail(True)
   Else
      Call EnabledDetail(False)
   End If
   
   mLock.UnlockUI
   If cboRecorderName.Visible And cboRecorderName.Enabled Then
      cboRecorderName.SetFocus
   End If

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
Private Function AddDetail() As Boolean
On Error GoTo ErrHandle
   
   Dim pData(COL.C_COUNT) As String
      
   If txtRemask.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRemask.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRemask.Visible And txtRemask.Enabled Then txtRemask.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtMoney.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMoney.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMoney.Visible And txtMoney.Enabled Then txtMoney.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If optRv.value Then
      pData(COL.C_TYPE) = optRv.Caption
      pData(COL.C_PARTICULAR_TYPE) = RV_TYPE
   ElseIf optEx.value Then
      pData(COL.C_TYPE) = optEx.Caption
      pData(COL.C_PARTICULAR_TYPE) = EX_TYPE
   End If
   pData(COL.C_ADD_SUB_LIST) = txtRemask.Text
   pData(COL.C_MONEY_AMT) = txtMoney.Text
   
   mCArray.Add pData
   mCGridEX.Rebind
   
   AddDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDetail")
   Err.Raise gErrhandler.LastErrNo, "AddDetail", gErrhandler.LastErrMsg
End Function
Private Sub cmdAddList_Click()
On Error GoTo ErrHandle

   Call SetButtonDetail(Add)
   txtRemask.Text = ""
   txtMoney.Text = ""
   If optRv.Enabled Then
      optRv.SetFocus
   End If
   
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

   If iMode = Add Then
      iMode = Initial
      Call ClearField
      If grdData.row > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
   ElseIf iMode = edit Then
      Call LoadData
      iMode = Ready
   End If
   
   Call SetLocalMode(iMode)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   
   If grdData.rowCount > 0 Then
      Call SetButtonDetail(Ready)
      Call EnabledDetail(True)
      grdData.Enabled = True
   Else
      Call SetButtonDetail(Initial)
      Call EnabledDetail(False)
   End If
   Call SetFocusGrid
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearField
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLocalMode(Initial)
   
   mLock.UnlockUI
   If cmdSearch.Visible And cmdSearch.Enabled Then
      cmdSearch.SetFocus
   End If
      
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
   
   sDetail = "รายละเอียดรายการที่บวก / หัก ระหว่างงวด"
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
  
   Call mCArray.Remove(grdData.row)
   mCGridEX.Rebind
   Call SetButtonDetail(Ready)
   If Not grdData.rowCount > 0 Then
      optRv.value = True
      txtRemask.Text = ""
      txtMoney.Text = ""
   End If
   
   Call CalculateBalance
   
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
   
   Call SetLocalMode(iMode)
   
   If cboRecorderName.Visible And cboRecorderName.Enabled Then
      cboRecorderName.SetFocus
   End If
   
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

   Dim pData(COL.C_COUNT) As String
    
   EditDetail = False
   
   If txtRemask.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRemask.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRemask.Visible And txtRemask.Enabled Then txtRemask.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtMoney.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMoney.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMoney.Visible And txtMoney.Enabled Then txtMoney.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If optRv.value Then
      mCArray(grdData.row, COL.C_TYPE) = optRv.Caption
      mCArray(grdData.row, COL.C_PARTICULAR_TYPE) = RV_TYPE
   ElseIf optEx.value Then
      mCArray(grdData.row, COL.C_TYPE) = optEx.Caption
      mCArray(grdData.row, COL.C_PARTICULAR_TYPE) = EX_TYPE
   End If
   mCArray(grdData.row, COL.C_ADD_SUB_LIST) = txtRemask.Text
   mCArray(grdData.row, COL.C_MONEY_AMT) = txtMoney.Text
   
   Call mCGridEX.RefreshRowIndex(grdData.row)
   
   EditDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditDetail")
   Err.Raise gErrhandler.LastErrNo, "EditDetail", gErrhandler.LastErrMsg
End Function
Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

      If Not EditDetail Then GoTo BEFORE_EXIT
      
      If grdData.Enabled Then
         grdData.SetFocus
      End If
      
      Call CalculateBalance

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
   
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Set mClsOrg = New clsOrg
   Call OnCmdOrgClick(MskOrg, txtOrgName, mClsOrg)
   sORG_ID = mClsOrg.ORG_ID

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   If LoadData Then
      iMode = Ready
      Call SetFocusGrid
   Else
      iMode = Initial
   End If
   
   Call SetLocalMode(iMode)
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
   txtRemask.Text = ""
   txtMoney.Text = ""
   mLock.UnlockUI
   If optRv.Enabled Then
      optRv.SetFocus
   End If
   
   Call CalculateBalance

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
   Call mLock.init(Me)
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
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   cboRecorderName.Clone = gCboOfficer
   cboRecorderName.LockLevel = cbsOffice
   
   
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   MskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   sORG_ID = gUser.ORG_ID
   If gUser.ORG_CENTER = "Y" Then
      MskOrg.Enabled = True
      cmdOrg.Enabled = True
   Else
      MskOrg.Enabled = False
      cmdOrg.Enabled = False
   End If

   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   Call SetTabindex
   If bS513 Then
      Call LoadAddData
      iMode = Add
      txtBookBankName.Text = mBB_NAME
      
   Else
      iMode = Initial
   End If
   Call SetLocalMode(iMode)
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS512s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS512s
   frm.gOPTION_STATUS = True
   frm.gSRH_OPTION = OPTION_TYPE
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      Call ClearField
      mBB_REMAIN_ID = frm.gBB_REMAIN_ID
      mBOOK_BANK_ID = frm.gBOOK_BANK_ID
      MskOrg.Text = frm.gORG_CODE
      txtOrgName.Text = frm.gORG_NAME
      sORG_ID = frm.gORG_ID
      If LoadData Then
         iMode = Ready
         Call SetFocusGrid
      Else
         iMode = Initial
         MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName = gUser.ORG_NAME
         sORG_ID = gUser.ORG_ID
      End If
   End If
   Unload frm
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS512 = Nothing
   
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

   Dim i As Long
   Dim sMoney_type As String
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row
   
   sMoney_type = mCArray.DATA(i, COL.C_PARTICULAR_TYPE)
   Select Case sMoney_type
      Case RV_TYPE
         optRv.value = True
      Case EX_TYPE
         optEx.value = True
   End Select

   txtRemask.Text = mCArray.DATA(i, COL.C_ADD_SUB_LIST)
   txtMoney.Text = mCArray.DATA(i, COL.C_MONEY_AMT)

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
   sORG_ID = ""
   MskOrg.tag = ""
   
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
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(mClsOrg, MskOrg) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskOrg.Text = mClsOrg.ORG_FULLCODE
      txtOrgName.Text = mClsOrg.ORG_NAME
      MskOrg.tag = mClsOrg.ORG_ID
      sORG_ID = mClsOrg.ORG_ID
   End If

BEFORE_EXIT:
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

Private Sub txtAmt_Change()
On Error GoTo ErrHandle

   Call CalculateBalance

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmt_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtGfmis_Change()
On Error GoTo ErrHandle

   Call CalculateBalance

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtGfmis_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtGfmis_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtGfmis)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtGfmis_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMoney_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMoney)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMoney_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRecoderPos_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRecoderPos)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecoderPos_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
