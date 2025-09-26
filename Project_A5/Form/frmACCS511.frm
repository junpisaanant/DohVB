VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS511 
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
      Left            =   8880
      TabIndex        =   25
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4170
      TabIndex        =   24
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   23
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   22
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม "
      Height          =   375
      Left            =   30
      TabIndex        =   21
      Top             =   6615
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   30
      TabIndex        =   27
      Top             =   30
      Width           =   11580
      Begin EMS.SmartTextBox txtMonth 
         Height          =   315
         Left            =   8370
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   270
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.ComboSelect cboRecorderName 
         Height          =   315
         Left            =   1455
         TabIndex        =   4
         Top             =   990
         Width           =   3420
         _ExtentX        =   6033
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
      Begin EMS.SmartTextBox txtAmt 
         Height          =   315
         Left            =   8370
         TabIndex        =   8
         Top             =   990
         Width           =   1530
         _ExtentX        =   2699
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
         Left            =   9510
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   637
         Width           =   375
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   9690
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   270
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
      Begin EMS.SmartTextBox txtBookBankNo 
         Height          =   315
         Left            =   4860
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   630
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
         Left            =   2640
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   270
         Width           =   3525
         _ExtentX        =   6218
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
         Left            =   2220
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   267
         Width           =   375
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   90
         TabIndex        =   28
         Top             =   6030
         Width           =   11355
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9430
            TabIndex        =   34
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
            TabIndex        =   35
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
            TabIndex        =   36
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
            TabIndex        =   37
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
            TabIndex        =   32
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
            TabIndex        =   31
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
            TabIndex        =   30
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
            TabIndex        =   29
            Top             =   130
            Width           =   435
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Left            =   8370
         TabIndex        =   6
         Top             =   637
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
      Begin MSMask.MaskEdBox MskOrg 
         Height          =   315
         Left            =   1455
         TabIndex        =   0
         Top             =   270
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRecoderPos 
         Height          =   315
         Left            =   1455
         TabIndex        =   5
         Top             =   1350
         Width           =   3390
         _ExtentX        =   5980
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
      Begin EMS.SmartTextBox txtBookBank 
         Height          =   315
         Left            =   1455
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   630
         Width           =   3360
         _ExtentX        =   5927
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
      Begin VB.Frame FrameIndex1 
         BackColor       =   &H00E8EFE0&
         Height          =   3915
         Left            =   150
         TabIndex        =   33
         Top             =   2130
         Width           =   11300
         Begin VB.CommandButton cmdEditDetai 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9495
            TabIndex        =   66
            Top             =   2610
            Width           =   1500
         End
         Begin EMS.SmartTextBox txtDetail 
            Height          =   315
            Left            =   1950
            TabIndex        =   65
            TabStop         =   0   'False
            Top             =   3000
            Width           =   7215
            _ExtentX        =   12726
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
         Begin VB.OptionButton optOther 
            BackColor       =   &H00E8EFE0&
            Caption         =   "อื่นๆ"
            Height          =   315
            Left            =   3960
            TabIndex        =   63
            Top             =   2250
            Width           =   675
         End
         Begin VB.CommandButton cmdDelCheque 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   9495
            TabIndex        =   20
            Top             =   3000
            Width           =   1500
         End
         Begin VB.OptionButton optCheque 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เช็ค"
            Height          =   315
            Left            =   3030
            TabIndex        =   15
            Top             =   2250
            Width           =   705
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   315
            Left            =   1950
            TabIndex        =   14
            Top             =   2250
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.CommandButton cmdAddCheque 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   9495
            TabIndex        =   11
            Top             =   2220
            Width           =   1500
         End
         Begin EMS.SmartTextBox txtMoney 
            Height          =   315
            Left            =   1950
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   3360
            Width           =   1710
            _ExtentX        =   3016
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
         Begin EMS.SmartTextBox txtChequeDate 
            Height          =   315
            Left            =   6930
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   2640
            Width           =   1155
            _ExtentX        =   2037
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
         Begin VB.CommandButton cmdCheqe_NO 
            Caption         =   "เลือกรายการฝากเงิน"
            Height          =   375
            Left            =   4890
            TabIndex        =   13
            Top             =   2220
            Width           =   1890
         End
         Begin GridEX20.GridEX grdData 
            Height          =   1980
            Left            =   300
            TabIndex        =   12
            Top             =   180
            Width           =   10725
            _ExtentX        =   18918
            _ExtentY        =   3493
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
            FormatStyle(1)  =   "frmACCS511.frx":0000
            FormatStyle(2)  =   "frmACCS511.frx":015C
            FormatStyle(3)  =   "frmACCS511.frx":020C
            FormatStyle(4)  =   "frmACCS511.frx":02C0
            FormatStyle(5)  =   "frmACCS511.frx":0398
            FormatStyle(6)  =   "frmACCS511.frx":0450
            FormatStyle(7)  =   "frmACCS511.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS511.frx":0550
         End
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Left            =   4410
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   2640
            Width           =   1155
            _ExtentX        =   2037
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
         Begin EMS.SmartTextBox txtTransDate 
            Height          =   315
            Left            =   1950
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   2640
            Width           =   1155
            _ExtentX        =   2037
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
         Begin VB.CommandButton cmdSaveDetai 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   9495
            TabIndex        =   57
            Top             =   2610
            Width           =   1500
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   9495
            TabIndex        =   58
            Top             =   3000
            Width           =   1500
         End
         Begin VB.Label labDetail 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รายการเงินระหว่างทางอื่น ๆ"
            Height          =   195
            Left            =   105
            TabIndex        =   64
            Top             =   3060
            Width           =   1785
         End
         Begin VB.Label lblCashDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่นำฝาก"
            Height          =   195
            Left            =   1095
            TabIndex        =   56
            Top             =   2640
            Width           =   795
         End
         Begin VB.Label lblMoneyType 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ประเภทเงินที่นำฝาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   55
            Top             =   2310
            Width           =   1410
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            Height          =   195
            Left            =   3810
            TabIndex        =   49
            Top             =   3420
            Width           =   285
         End
         Begin VB.Label labAmount 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Left            =   1125
            TabIndex        =   48
            Top             =   3420
            Width           =   765
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่เช็ค"
            Height          =   195
            Left            =   6210
            TabIndex        =   47
            Top             =   2700
            Width           =   600
         End
         Begin VB.Label lblChequeNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เช็คเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3705
            TabIndex        =   46
            Top             =   2700
            Width           =   645
         End
      End
      Begin VB.Frame FrameIndex2 
         BackColor       =   &H00E8EFE0&
         Height          =   3915
         Left            =   150
         TabIndex        =   50
         Top             =   2130
         Width           =   11300
         Begin GridEX20.GridEX grdData2 
            Height          =   3510
            Left            =   180
            TabIndex        =   51
            Top             =   270
            Width           =   10935
            _ExtentX        =   19288
            _ExtentY        =   6191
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
            FormatStyle(1)  =   "frmACCS511.frx":0728
            FormatStyle(2)  =   "frmACCS511.frx":0884
            FormatStyle(3)  =   "frmACCS511.frx":0934
            FormatStyle(4)  =   "frmACCS511.frx":09E8
            FormatStyle(5)  =   "frmACCS511.frx":0AC0
            FormatStyle(6)  =   "frmACCS511.frx":0B78
            FormatStyle(7)  =   "frmACCS511.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmACCS511.frx":0C78
         End
      End
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   405
         Left            =   150
         TabIndex        =   10
         Top             =   1800
         Width           =   5235
         _ExtentX        =   9234
         _ExtentY        =   714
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
      Begin EMS.SmartTextBox txtBalance 
         Height          =   315
         Left            =   8370
         TabIndex        =   60
         TabStop         =   0   'False
         Top             =   1350
         Width           =   1530
         _ExtentX        =   2699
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยอดคงเหลือสุทธิ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7200
         TabIndex        =   62
         Top             =   1410
         Width           =   1125
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Left            =   9945
         TabIndex        =   61
         Top             =   1410
         Width           =   285
      End
      Begin VB.Label lblPos 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่งผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   225
         TabIndex        =   54
         Top             =   1410
         Width           =   1140
      End
      Begin VB.Label lblName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   630
         TabIndex        =   53
         Top             =   1050
         Width           =   735
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   195
         Left            =   9945
         TabIndex        =   45
         Top             =   1050
         Width           =   285
      End
      Begin VB.Label lblAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยอดคงเหลือตามสมุดบัญชีเงินฝาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6000
         TabIndex        =   44
         Top             =   1050
         Width           =   2325
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยอดคงเหลือ ณ วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6945
         TabIndex        =   43
         Top             =   690
         Width           =   1380
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "/"
         Height          =   195
         Left            =   9540
         TabIndex        =   42
         Top             =   270
         Width           =   75
      End
      Begin VB.Label lblMonth 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยอดคงเหลือประจำเดือน / ปี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6390
         TabIndex        =   41
         Top             =   330
         Width           =   1935
      End
      Begin VB.Label lblBookBank 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อสมุดบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   525
         TabIndex        =   40
         Top             =   705
         Width           =   840
      End
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   675
         TabIndex        =   38
         Top             =   330
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10275
      TabIndex        =   26
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10275
      TabIndex        =   52
      Top             =   6615
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS511"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS511"
Private Const SCREEN_ID = "ACCS511"
Private Const TITLE_NAME = "การบันทึกยอดคงเหลือของบัญชีเงินฝากธนาคารพาณิชย์"

Private Const OPTION_TYPE = "B"
Private Const CASH_TYPE = "C"
Private Const CHEQUE_TYPE = "Q"
Private Const OTHER_TYPE = "O"
Private cnDtl As Boolean

Private Enum COL_RVCheque 'Tab เงินฝากระหว่างทาง
   NO = 0
   ADD_SUB_LIST
   MONEY_AMT
   PARTICULAR_TYPE
   RV_CHEQUE_ID
   BANK_TRANS_ID
   MONEY_TYPE
   CHEQUE_NO
   CHEQUE_DATE
   BB_REMAIN_ID
   TRANS_DATE
   count
End Enum

Private Enum COL_EXCheque ' Tab เช็คที่ยังไม่นำไปขึ้นเงิน
   NO = 0
   EX_ADD_SUB_LIST
   EX_MONEY_AMT
   EX_PARTICULAR_TYPE
   EX_CHEQUE_ID
   EX_BANK_TRANS_ID
   EX_CHEQUE_NO
   EX_CHEQUE_DATE
   EX_TRANS_DATE
   BB_REMAIN_ID
   count
End Enum

Private Enum COL_Cheque
   CHEQUE_DATE = 0
   CHEQUE_NO
   BANK_NAME
   TRANS_AMT
   CHEQUE_ID
   BRANCH_NAME
   count
End Enum
Private mBB_REMAIN_ID As String
Private mCHEQUE_ID As String
Private mBOOK_BANK_ID As String
Private mADD_SUB_LIST As String
Private mBANK_TRANS_ID As String
Private mCHEQUE_SELECT As Boolean
Private mMonth As String
Private mYear As String
Private sORG_ID As String
Private sOrg_Code As String
Private sORG_NAME As String
Private mTmpBB_MONTH As String
Private mTmpBB_YEAR As String
Private mTmpBUDGET_YEAR As String
Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mCArrayCbo As CgrdArray
Private mCGridEX As CGridEX
Private mCGridEX2 As CGridEX
Private mLock As clsLockUI
Private bS513 As Boolean
Private mBB_MONTH As String
Private mBB_YEAR As String
Private iMode As Enum_ScrMode
Private bLoadCOmplete As Boolean
Private mBB_NAME As String
Private mAcc_code As String

Public Property Let BB_NAME(val As String)
   mBB_NAME = val
End Property

Public Property Let acc_code(val As String)
   mAcc_code = val
End Property

Public Property Let BB_ID(val As String)
   mBOOK_BANK_ID = val
End Property
Public Property Let BB_MONTH(val As String)
   mMonth = val
   mTmpBB_MONTH = val
End Property
Public Property Let BB_YEAR(val As String)
   mYear = val
   mTmpBB_YEAR = val
End Property
Public Property Let budgetYear(val As String)
   mTmpBUDGET_YEAR = val
End Property
Public Property Let S513(value As Boolean)
   bS513 = value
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
   mskDate.Text = gConstMskDate
   cboRecorderName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearRVDetail()
On Error GoTo ErrHandle

If cnDtl = False Then
   txtTransDate.Text = ""
   mCHEQUE_ID = ""
   txtChequeNo.Text = ""
   txtChequeDate.Text = ""
   txtMoney.Text = ""
   txtDetail.Text = ""
   mADD_SUB_LIST = ""
   mBANK_TRANS_ID = ""
   mCHEQUE_SELECT = False
End If

'Debug.Print "inside ClearRVDetail "; txtDetail.Text
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearRVDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearRVDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If
      If TypeOf obj Is OptionButton Then
         obj.Enabled = pFlag
      End If
   Next obj
   
   If iMode = edit Or iMode = Add Then
         cmdDate.Enabled = True
         mskDate.Enabled = True
         cboRecorderName.Enabled = True
         txtRecoderPos.Locked = False
         txtAmt.Locked = False
    Else
         cmdDate.Enabled = pFlag
         mskDate.Enabled = pFlag
         cboRecorderName.Enabled = pFlag
    End If
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim sMonthFromDate As String
   Dim sMonth As String
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   ValidateData = False
      
   If txtMonth.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMonth.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMonth.Visible And txtMonth.Enabled Then txtMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(mskDate.Text, True, , lblDate.Caption, , True) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then mskDate.SetFocus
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
   
   If txtAmt.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmt.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmt.Visible And txtAmt.Enabled Then txtAmt.SetFocus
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

Private Sub CalculateBalance()
On Error GoTo ErrHandle

   Dim dbl_Balance As Double
   Dim i As Long
   
   If CDbl(Unformat_Money(txtAmt.Text)) <> 0 Then
      dbl_Balance = dbl_Balance + CDbl(txtAmt.Text)
   End If
   
   If mCArray.ItemCount > 0 Then
      For i = 0 To mCArray.ItemCount - 1
         dbl_Balance = dbl_Balance + CDbl(UnFormat_Number(mCArray(i + 1, COL_RVCheque.MONEY_AMT)))
      Next i
   End If
   
   If mCArray2.ItemCount > 0 Then
      For i = 0 To mCArray2.ItemCount - 1
         dbl_Balance = dbl_Balance - CDbl(UnFormat_Number(mCArray2(i + 1, COL_EXCheque.EX_MONEY_AMT)))
      Next i
   End If
   
   txtBalance.Text = Format_Money(str(dbl_Balance))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateBalance")
   Err.Raise gErrhandler.LastErrNo, "CalculateBalance", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData() As String
   Dim sMonth As String

   LoadData = False
   
   mCArray.Clear
   mCArray2.Clear
   
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_ID", mBB_REMAIN_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OPTION_TYPE", OPTION_TYPE) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A5_GetBookBankRemain", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
      
   txtBookBank.Text = SASDGetValue(gSaSc, rcode, "BOOK_BANK_NAME")
   txtBookBankNo.Text = Format_BookBankNo(SASDGetValue(gSaSc, rcode, "BOOK_BANK_NO"))
   sMonth = SASDGetValue(gSaSc, rcode, "BB_REMAIN_MONTH")
   Call GetMonthFromNum(sMonth, txtMonth)
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BB_REMAIN_YEAR")
   mskDate.Text = modDate.ThaiDate(SASDGetValue(gSaSc, rcode, "BB_REMAIN_DATE"))
   txtAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "BB_REMAIN_AMT"))
   txtBalance.Text = Format_Number(SASDGetValue(gSaSc, rcode, "BALANCE_AMT"))
   cboRecorderName.Text = SASDGetValue(gSaSc, rcode, "RECORDER_NAME")
   txtRecoderPos.Text = SASDGetValue(gSaSc, rcode, "RECORDER_POS")
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   mBOOK_BANK_ID = SASDGetValue(gSaSc, rcode, "BOOK_BANK_ID")
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   If rowCount > 0 Then
      Call cls.Init(gSaSc, RowPipe, rowCount, COL_RVCheque.count, rcode)
      
      ReDim pData(COL_RVCheque.count) As String
      For i = 0 To rowCount - 1
         Call cls.SetValue(i, "RECORD")
         pData(COL_RVCheque.NO) = i + 1
         pData(COL_RVCheque.ADD_SUB_LIST) = cls.GetValue(i)
         pData(COL_RVCheque.MONEY_AMT) = Format_Money(cls.GetValue(i))
         pData(COL_RVCheque.PARTICULAR_TYPE) = cls.GetValue(i)
         pData(COL_RVCheque.RV_CHEQUE_ID) = cls.GetValue(i)
         pData(COL_RVCheque.BANK_TRANS_ID) = cls.GetValue(i)
         pData(COL_RVCheque.MONEY_TYPE) = cls.GetValue(i)
         pData(COL_RVCheque.CHEQUE_NO) = cls.GetValue(i)
         pData(COL_RVCheque.CHEQUE_DATE) = ThaiDate(cls.GetValue(i))
         pData(COL_RVCheque.BB_REMAIN_ID) = cls.GetValue(i)
         pData(COL_RVCheque.TRANS_DATE) = ThaiDate(cls.GetValue(i))
         mCArray.Add pData
      Next i
         
   End If

   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   
   If rowCount > 0 Then
      Call cls.Init(gSaSc, RowPipe, rowCount, COL_EXCheque.count, rcode)
  
      ReDim pData(COL_EXCheque.count) As String
      For i = 0 To rowCount - 1
         Call cls.SetValue(i, "RECORD_2")
         pData(COL_EXCheque.NO) = i + 1
         pData(COL_EXCheque.EX_ADD_SUB_LIST) = cls.GetValue(i)
         pData(COL_EXCheque.EX_MONEY_AMT) = Format_Money(cls.GetValue(i))
         pData(COL_EXCheque.EX_PARTICULAR_TYPE) = cls.GetValue(i)
         pData(COL_EXCheque.EX_CHEQUE_ID) = cls.GetValue(i)
         pData(COL_EXCheque.EX_BANK_TRANS_ID) = cls.GetValue(i)
         pData(COL_EXCheque.EX_CHEQUE_NO) = cls.GetValue(i)
         pData(COL_EXCheque.EX_CHEQUE_DATE) = ThaiDate(cls.GetValue(i))
         pData(COL_EXCheque.EX_TRANS_DATE) = ThaiDate(cls.GetValue(i))
         pData(COL_EXCheque.BB_REMAIN_ID) = cls.GetValue(i)
  
         mCArray2.Add pData
      Next i
      
   End If
     
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   mCGridEX2.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   Dim sMoney_type As String
   
   If mCArray.ItemCount <= 0 Or grdData.row < 1 Then
         txtChequeDate.Text = ""
         txtMoney.Text = ""
         txtChequeNo.Text = ""
         txtTransDate.Text = ""
         txtDetail.Text = ""
         optCash.value = True
        GoTo BEFORE_EXIT
   End If
   
   i = grdData.row
   
   sMoney_type = mCArray.data(i, COL_RVCheque.MONEY_TYPE)
   Select Case sMoney_type
      Case CASH_TYPE
         optCash.value = True
      Case CHEQUE_TYPE
         optCheque.value = True
      Case OTHER_TYPE
         optOther.value = True
   End Select

   txtChequeDate.Text = mCArray.data(i, COL_RVCheque.CHEQUE_DATE)
   txtMoney.Text = Unformat_Money(mCArray.data(i, COL_RVCheque.MONEY_AMT))
   txtChequeNo.Text = mCArray.data(i, COL_RVCheque.CHEQUE_NO)
   txtTransDate.Text = mCArray.data(i, COL_RVCheque.TRANS_DATE)
   If sMoney_type = OTHER_TYPE Then
      txtDetail.Text = mCArray.data(i, COL_RVCheque.ADD_SUB_LIST)
   Else
      txtDetail.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)

   m_TotalWidth = 9
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)


   Call mCArray.Init(COL_RVCheque.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX2 = New CGridEX
Set mCArray2 = New CgrdArray

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)

   m_TotalWidth = 9
   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 300)


   Call mCArray2.Init(COL_EXCheque.count)
   Call mCGridEX2.InitObject(grdData2, mCArray2, , False)


   mCGridEX2.AutoSortColumn = False
   mCGridEX2.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   Err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub

Private Function LoadAddData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData(COL_EXCheque.count) As String
   Dim sYear As String
   Dim sMonth As String
   Dim sYYYYMM As String
   bLoadCOmplete = False
   LoadAddData = False
   mCArray2.Clear

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_MONTH", mMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_YEAR", mYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mBOOK_BANK_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A5_LstExBookBankRemain", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   sYYYYMM = Trim$(SASDGetValue(gSaSc, rcode, "YYYYMM"))
   txtYear.Text = val(Mid(sYYYYMM, 1, 4))
   sMonth = Mid(sYYYYMM, 5, 2)
   Call GetMonthFromNum(sMonth, txtMonth)
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   If rowCount > 0 Then
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, ColumnPipe, rowCount, COL_EXCheque.count, rcode)
      Call cls.SetValue(COL_EXCheque.EX_PARTICULAR_TYPE, "EX_PARTICULAR_TYPE")
      Call cls.SetValue(COL_EXCheque.EX_BANK_TRANS_ID, "EX_BANK_TRANS_ID")
      Call cls.SetValue(COL_EXCheque.EX_CHEQUE_ID, "EX_CHEQUE_ID")
      Call cls.SetValue(COL_EXCheque.EX_MONEY_AMT, "EX_MONEY_AMT")
      Call cls.SetValue(COL_EXCheque.EX_CHEQUE_NO, "EX_CHEQUE_NO")
      Call cls.SetValue(COL_EXCheque.EX_CHEQUE_DATE, "EX_CHEQUE_DATE")
      Call cls.SetValue(COL_EXCheque.EX_ADD_SUB_LIST, "EX_ADD_SUB_LIST")
      Call cls.SetValue(COL_EXCheque.BB_REMAIN_ID, "BB_REMAIN_ID")
      Call cls.SetValue(COL_EXCheque.EX_TRANS_DATE, "EX_TRANS_DATE")
      
      For i = 0 To rowCount - 1
         pData(COL_EXCheque.NO) = i + 1
         pData(COL_EXCheque.EX_PARTICULAR_TYPE) = cls.GetValue(COL_EXCheque.EX_PARTICULAR_TYPE)
         pData(COL_EXCheque.EX_BANK_TRANS_ID) = cls.GetValue(COL_EXCheque.EX_BANK_TRANS_ID)
         pData(COL_EXCheque.EX_CHEQUE_ID) = cls.GetValue(COL_EXCheque.EX_CHEQUE_ID)
         pData(COL_EXCheque.EX_MONEY_AMT) = Format_Money(cls.GetValue(COL_EXCheque.EX_MONEY_AMT))
         pData(COL_EXCheque.EX_CHEQUE_NO) = cls.GetValue(COL_EXCheque.EX_CHEQUE_NO)
         pData(COL_EXCheque.EX_CHEQUE_DATE) = ThaiDate(cls.GetValue(COL_EXCheque.EX_CHEQUE_DATE))
         pData(COL_EXCheque.EX_ADD_SUB_LIST) = cls.GetValue(COL_EXCheque.EX_ADD_SUB_LIST)
         pData(COL_EXCheque.BB_REMAIN_ID) = cls.GetValue(COL_EXCheque.BB_REMAIN_ID)
         pData(COL_EXCheque.EX_TRANS_DATE) = ThaiDate(cls.GetValue(COL_EXCheque.EX_TRANS_DATE))
               
         mCArray2.Add pData
      Next i
      
   End If
   
   LoadAddData = True
   bLoadCOmplete = True
   
   Call CalculateBalance
BEFORE_EXIT:
   mCGridEX2.Rebind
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
   Dim sRecorderName As String
   Dim sRecorderPos As String
   Dim sRecordCount As Long
   Dim sBudgetYear As String
   Dim count As Long

   SaveData = False
   
   Call GetNumberFromTextMonth(txtMonth, sMonth)
   sYear = Trim$(txtYear.Text)
   sBB_Remain_Date = DateDMY2YMD(mskDate.Text)
   sAmt = UnFormat_Number(txtAmt.Text)
   sRecorderName = cboRecorderName.Text
   sRecorderPos = txtRecoderPos.Text
   sRecordCount = grdData.rowCount + grdData2.rowCount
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
   
   For i = 0 To grdData.rowCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "PARTICULAR_TYPE", "A", i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RV_CHEQUE_ID", mCArray.data(i + 1, COL_RVCheque.RV_CHEQUE_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONEY_AMT", UnFormat_Number(mCArray.data(i + 1, COL_RVCheque.MONEY_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BANK_TRANS_ID", mCArray.data(i + 1, COL_RVCheque.BANK_TRANS_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ADD_SUB_LIST", mCArray.data(i + 1, COL_RVCheque.ADD_SUB_LIST), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TRANS_DATE", DateDMY2YMD(mCArray.data(i + 1, COL_RVCheque.TRANS_DATE)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONEY_TYPE", mCArray.data(i + 1, COL_RVCheque.MONEY_TYPE), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CHEQUE_NO", mCArray.data(i + 1, COL_RVCheque.CHEQUE_NO), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CHEQUE_DATE", DateDMY2YMD(mCArray.data(i + 1, COL_RVCheque.CHEQUE_DATE)), i) Then GoTo BEFORE_EXIT
   Next i
   
   count = 1
   For i = grdData.rowCount To sRecordCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "PARTICULAR_TYPE", "S", i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EX_CHEQUE_ID", mCArray2.data(count, COL_EXCheque.EX_CHEQUE_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONEY_AMT", UnFormat_Number(mCArray2.data(count, COL_EXCheque.EX_MONEY_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BANK_TRANS_ID", mCArray2.data(count, COL_EXCheque.EX_BANK_TRANS_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ADD_SUB_LIST", mCArray2.data(count, COL_EXCheque.EX_ADD_SUB_LIST), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TRANS_DATE", DateDMY2YMD(mCArray2.data(count, COL_EXCheque.EX_TRANS_DATE)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONEY_TYPE", CHEQUE_TYPE, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CHEQUE_NO", mCArray2.data(count, COL_EXCheque.EX_CHEQUE_NO), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CHEQUE_DATE", DateDMY2YMD(mCArray2.data(count, COL_EXCheque.EX_CHEQUE_DATE)), i) Then GoTo BEFORE_EXIT
      count = count + 1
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

Private Sub set_mode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case Initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdAddCheque.Visible = False
         cmdAddCheque.Enabled = False
         cmdDelCheque.Visible = False
         cmdEditDetai.Visible = False
         cmdDelCheque.Enabled = False
         cmdEditDetai.Enabled = False
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         Call SetModeDetail(Accept)
      Case Add, edit
         If mode = Add Then
            cmdAdd.Visible = True
            cmdAdd.Enabled = False
            cmdEdit.Visible = False
            cmdEdit.Enabled = False
         ElseIf mode = edit Then
            cmdAdd.Visible = False
            cmdAdd.Enabled = False
            cmdEdit.Visible = True
            cmdEdit.Enabled = False
         End If
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdAddCheque.Visible = True
         cmdAddCheque.Enabled = True
         cmdDelCheque.Visible = True
         cmdEditDetai.Visible = True
         If mCArray.ItemCount > 0 Then
            If optOther.value = True Then
               cmdDelCheque.Enabled = True
               cmdEditDetai.Enabled = True
            Else
               cmdDelCheque.Enabled = True
               cmdEditDetai.Enabled = False
            End If
            Call SetModeDetail(Ready)
         Else
            cmdDelCheque.Enabled = False
            cmdEditDetai.Enabled = False
            Call SetModeDetail(Initial)
         End If
         cmdSearch.Visible = False
         cmdSearch.Enabled = False
      
      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdAddCheque.Visible = False
         cmdAddCheque.Enabled = False
         cmdDelCheque.Visible = False
         cmdDelCheque.Enabled = False
         cmdEditDetai.Visible = False
         cmdEditDetai.Enabled = False
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         If sORG_ID = gUser.ORG_ID Then
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         Else
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         End If
         Call SetModeDetail(Accept)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "set_mode")
   Err.Raise gErrhandler.LastErrNo, "set_mode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   MskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   txtBookBank.TabIndex = Index
   Index = Index + 1
   txtBookBankNo.TabIndex = Index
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
   txtBalance.TabIndex = Index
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
   cmdAddCheque.TabIndex = Index
   Index = Index + 1
   cmdEditDetai.TabIndex = Index
   Index = Index + 1
   cmdDelCheque.TabIndex = Index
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
   
   Dim frm As frmACCS511_1
   
   iMode = Add
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   sORG_ID = gUser.ORG_ID
   txtOrgName.Text = gUser.ORG_NAME
   mCHEQUE_SELECT = False
   
   Call ClearField
   
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If grdData2.rowCount > 0 Then
      mCArray2.Clear
      mCGridEX2.Rebind
   End If
   
   Set frm = New frmACCS511_1
   frm.gOPTION_STATUS = True
   frm.gSRH_OPTION = OPTION_TYPE
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mBOOK_BANK_ID = frm.gBOOK_BANK_ID
      txtBookBank.Text = frm.gBOOK_BANK_NAME
      txtBookBankNo.Text = Format_BookBankNo(frm.gBOOK_BANK_NO)
      mMonth = frm.gMONTH
      mYear = frm.gYEAR
   Else
      iMode = Initial
      GoTo BEFORE_EXIT
   End If

   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   If grdData2.ItemCount > 0 Then
      mCArray2.Clear
      mCGridEX2.Rebind
   End If
   
   If LoadAddData Then
      iMode = Add
      Call SetControl(True)
   Else
      iMode = Initial
      Call ClearField
      Call SetControl(False)
   End If
   
BEFORE_EXIT:
   Call set_mode(iMode)
   Unload frm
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

Private Sub EnabledControl(value As Boolean)
On Error GoTo ErrHandle
   optCash.Enabled = value
   optCheque.Enabled = value
   optOther.Enabled = value
   cmdCheqe_NO.Enabled = value
   grdData.Enabled = Not value
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledControl")
   Err.Raise gErrhandler.LastErrNo, "EnabledControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeDetail(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If mode = Ready And mCArray.ItemCount <= 0 Then mode = Initial
   
   Select Case mode
      Case Initial, Accept
         cmdDelCheque.Visible = False
         cmdEditDetai.Visible = False
         cmdSaveDetai.Visible = False
         cmdCancelDetail.Visible = False
         If mode = Initial Then
            cmdAddCheque.Visible = True
            cmdAddCheque.Enabled = True
         Else
            cmdAddCheque.Visible = False
         End If
         Call EnabledControl(False)
      Case Add
         cmdDelCheque.Visible = False
         cmdEditDetai.Visible = False
         cmdSaveDetai.Visible = True
         cmdCancelDetail.Visible = True
         cmdAddCheque.Visible = True
         cmdAddCheque.Enabled = False
         optCash.value = True
         Call EnabledControl(True)
      Case Ready
         If mCArray.ItemCount > 0 Or grdData.row > 0 Then
               cmdDelCheque.Visible = True
               cmdEditDetai.Visible = True
               If mCArray.data(grdData.row, COL_RVCheque.MONEY_TYPE) = OTHER_TYPE Then
                     cmdDelCheque.Enabled = True
                     cmdEditDetai.Enabled = True
                     txtDetail.Enabled = True
                     txtMoney.Enabled = True
               Else
                     cmdDelCheque.Enabled = True
                     cmdEditDetai.Enabled = False
                     txtDetail.Enabled = False
                     txtMoney.Enabled = False
               End If
         Else
               cmdDelCheque.Visible = False
               cmdEditDetai.Visible = False
         End If
        
         cmdSaveDetai.Visible = False
         cmdCancelDetail.Visible = False
         cmdAddCheque.Visible = True
         cmdAddCheque.Enabled = True
         Call EnabledControl(False)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeDetail")
   Err.Raise gErrhandler.LastErrNo, "SetModeDetail", gErrhandler.LastErrMsg
End Sub

Private Function AddDetail() As Boolean
On Error GoTo ErrHandle

   If Not mCHEQUE_SELECT Then
      If optOther.value = False Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, cmdCheqe_NO.Caption, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mBANK_TRANS_ID <> "" And optOther.value = False Then
      If Not ChkDupGridData(mCArray, mBANK_TRANS_ID, 0, COL_RVCheque.BANK_TRANS_ID) Then
         MsgBox GetMsg(Duplicate_Data, "รายการฝากเงิน"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdCheqe_NO.Visible And cmdCheqe_NO.Enabled Then
            cmdCheqe_NO.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mCHEQUE_ID <> "" And optOther.value = False Then
      If Not ChkDupGridData(mCArray, mCHEQUE_ID, 0, COL_RVCheque.RV_CHEQUE_ID) Then
         MsgBox GetMsg(Duplicate_Data, "รายการฝากเงิน"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdCheqe_NO.Visible And cmdCheqe_NO.Enabled Then
            cmdCheqe_NO.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If optOther.value = True Then
      If txtDetail.Text = "" Then
         MsgBox GetMsg(Missing_Data, "รายการเงินระหว่างทางอื่น ๆ"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtDetail.Visible And txtDetail.Enabled Then
            txtDetail.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If txtMoney.Text = "" Or val(Unformat_Money(txtMoney.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "จำนวนเงิน"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtMoney.Visible And txtMoney.Enabled Then
            txtMoney.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      mADD_SUB_LIST = txtDetail.Text
   End If
   
   Dim pData(COL_RVCheque.count) As String
      
   pData(COL_RVCheque.NO) = mCArray.ItemCount + 1
   pData(COL_RVCheque.RV_CHEQUE_ID) = mCHEQUE_ID
   pData(COL_RVCheque.CHEQUE_DATE) = txtChequeDate.Text
   pData(COL_RVCheque.MONEY_AMT) = txtMoney.Text
   pData(COL_RVCheque.BANK_TRANS_ID) = mBANK_TRANS_ID
   pData(COL_RVCheque.ADD_SUB_LIST) = mADD_SUB_LIST
   pData(COL_RVCheque.TRANS_DATE) = txtTransDate.Text
   pData(COL_RVCheque.CHEQUE_NO) = txtChequeNo.Text
   
   If optCash.value Then
      pData(COL_RVCheque.MONEY_TYPE) = CASH_TYPE
   ElseIf optCheque.value Then
      pData(COL_RVCheque.MONEY_TYPE) = CHEQUE_TYPE
   ElseIf optOther.value Then
      pData(COL_RVCheque.MONEY_TYPE) = OTHER_TYPE
   End If
   
   mCArray.Add pData
   
   mCGridEX.Rebind
   
   
   If optOther.value = True Then
      cmdDelCheque.Enabled = True
      cmdEditDetai.Enabled = True
   Else
      cmdDelCheque.Enabled = True
      cmdEditDetai.Enabled = False
   End If
   
   Call CalculateBalance
   
   AddDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDetail")
   Err.Raise gErrhandler.LastErrNo, "AddDetail", gErrhandler.LastErrMsg
End Function

Private Sub cmdAddCheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   cnDtl = False
   Call SetModeDetail(Add)
   Call ClearRVDetail
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   Call ClearField
   If iMode = Add Then
      iMode = Initial
      If grdData.row > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      If grdData2.row > 0 Then
         mCArray2.Clear
         mCGridEX2.Rebind
      End If
      optCash.value = True
   ElseIf iMode = edit Then
      Call LoadData
      iMode = Ready
   End If
   
   Call set_mode(iMode)
   Call SetControl(False)
   Call SetFocusGrid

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
   If mCArray.ItemCount > 0 Then
      cnDtl = True
   Else
      cnDtl = False
   End If
   
   Call SetModeDetail(Ready)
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

Private Sub cmdDelCheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Long
   Dim sDetail As String
   cnDtl = False
   sDetail = "รายละเอียดเงินฝากระหว่างทาง"
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
     
   Call mCArray.Remove(grdData.row)
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, COL_RVCheque.NO) = i
   Next i
   mCGridEX.Rebind
   
   If grdData.rowCount <= 0 Then
      cmdDelCheque.Enabled = False
      cmdEditDetai.Enabled = False
      Call ClearRVDetail
   End If
   
   Call SetModeDetail(Ready)
   Call CalculateBalance
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelCheque_Click")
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
   If grdData2.rowCount > 0 Then
      mCArray2.Clear
      mCGridEX2.Rebind
   End If
   Call set_mode(Initial)
      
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   
   Call set_mode(iMode)
   Call SetControl(False)
   
   If cboRecorderName.Visible And cboRecorderName.Enabled Then
      cboRecorderName.SetFocus
   End If
   
   If mCArray.ItemCount > 0 And mCArray.data(grdData.row, COL_RVCheque.MONEY_TYPE) = OTHER_TYPE Then
       txtDetail.Locked = False
       txtMoney.Locked = False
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

Private Sub cmdEditDetai_Click()
On Error GoTo ErrHandle

    If optOther.value = True Then
      If txtDetail.Text = "" Then
         MsgBox GetMsg(Missing_Data, "รายการเงินระหว่างทางอื่น ๆ"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtDetail.Visible And txtDetail.Enabled Then
            txtDetail.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If txtMoney.Text = "" Or val(Unformat_Money(txtMoney.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "จำนวนเงิน"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtMoney.Visible And txtMoney.Enabled Then
            txtMoney.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      mADD_SUB_LIST = txtDetail.Text
   End If
   mCArray.data(grdData.row, COL_RVCheque.ADD_SUB_LIST) = txtDetail.Text
   mCArray.data(grdData.row, COL_RVCheque.MONEY_AMT) = txtMoney.Text
   Call mCGridEX.RefreshRowIndex(grdData.row)
   Call CalculateBalance
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetai_Click")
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
   
   Call set_mode(iMode)
   Call SetControl(False)
   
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

Private Sub cmdSaveDetai_Click()
On Error GoTo ErrHandle
   
   If Not AddDetail Then GoTo BEFORE_EXIT
      
   Call ClearRVDetail
   
   If optCash.Enabled Then optCash.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetai_Click")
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
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   
   Set mCArrayCbo = New CgrdArray
   sORG_ID = gUser.ORG_ID
   MskOrg.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   Call InitForm_Style(Me, True, True)
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   Call initGrid
   Call initGrid2
   cmdOrg.Enabled = False
      
   SmartTab1.AddMenu ("รายละเอียดเงินฝากระหว่างทาง")
   SmartTab1.AddMenu ("เช็คที่ยังไม่นำไปขึ้นเงิน")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   FrameIndex1.Visible = True
   FrameIndex2.Visible = False
      
   cboRecorderName.Clone = gCboOfficer
   cboRecorderName.LockLevel = cbsOffice
      
   If bS513 Then
      Call LoadAddData
      iMode = Add
      Call SetControl(True)
      txtBookBank.Text = mBB_NAME
      txtBookBankNo.Text = mAcc_code
   Else
      iMode = Initial
      Call SetControl(False)
   End If
   
   Call set_mode(iMode)
   Call SetTabindex
   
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
   Call Refresh_Tab_Control(Me)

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


Private Sub cmdCheqe_NO_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS527
Dim sMonth As String
Dim sYear As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS527
   frm.gOPTION_STATUS = True
   frm.gBOOK_BANK_ID = mBOOK_BANK_ID
   
   If optCash.value Then
      frm.gMONEY_TYPE = CASH_TYPE
   ElseIf optCheque.value Then
      frm.gMONEY_TYPE = CHEQUE_TYPE
   End If
   
   Call GetNumberFromTextMonth(txtMonth, sMonth)
   sYear = val(txtYear.Text) - 543
   frm.gMAX_YYYYMM = sYear & sMonth
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      mCHEQUE_ID = frm.gRV_CHEQUE_ID
      txtTransDate.Text = frm.gTRANS_DATE
      txtChequeDate.Text = frm.gCHEQUE_DATE
      txtChequeNo.Text = frm.gCHEQUE_NO
      txtMoney.Text = Unformat_Money(frm.gAMT)
      mADD_SUB_LIST = frm.gADD_SUB_LIST
      mBANK_TRANS_ID = frm.gBANK_TRANS_ID
      mCHEQUE_SELECT = True
   End If
   
   Unload frm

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS511s
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set frm = New frmACCS511s
   frm.gOPTION_STATUS = True
   frm.gSRH_OPTION = OPTION_TYPE
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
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
   
   Call set_mode(iMode)
   Call SetControl(False)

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
   Set mCGridEX2 = Nothing
   Set mCArray = Nothing
   Set mCArray2 = Nothing
   Set mCArrayCbo = Nothing
   Set frmACCS511 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   
   Call ClearField
   txtOrgName.Text = ""
   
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
   
   iMode = Initial
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrg) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskOrg.Text = cls.ORG_FULLCODE
      txtOrgName.Text = cls.ORG_NAME
      sORG_ID = cls.ORG_ID
   End If

   Call set_mode(iMode)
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

Private Sub optCash_Click()
On Error GoTo ErrHandle
   Call ClearRVDetail
   cmdCheqe_NO.Enabled = True
   txtDetail.Enabled = False
   txtMoney.Enabled = False
   labDetail.ForeColor = &H80000012
   labAmount.ForeColor = &H80000012
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCash_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optCheque_Click()
On Error GoTo ErrHandle
   Call ClearRVDetail
   cmdCheqe_NO.Enabled = True
   txtDetail.Enabled = False
   txtMoney.Enabled = False
   labDetail.ForeColor = &H80000012
   labAmount.ForeColor = &H80000012
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optOther_Click()
On Error GoTo ErrHandle
   Call ClearRVDetail
   cmdCheqe_NO.Enabled = False
   txtDetail.Enabled = True
   txtMoney.Enabled = True
   txtDetail.Locked = False
   txtMoney.Locked = False
   labDetail.ForeColor = &HFF0000
   labAmount.ForeColor = &HFF0000
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optOther_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(Index As Integer)
On Error GoTo ErrHandle
   If Index = 0 Then
      FrameIndex1.Visible = True
      FrameIndex2.Visible = False
   Else
      FrameIndex1.Visible = False
      FrameIndex2.Visible = True
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Dim sMoney_type As String

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
      
         If grdData.row = -1 Then
            grdData.row = 0
         End If
         
         mCHEQUE_SELECT = False
         sMoney_type = mCArray.data(grdData.row, COL_RVCheque.MONEY_TYPE)
         Select Case sMoney_type
            Case CASH_TYPE
               optCash.value = True
            Case CHEQUE_TYPE
               optCheque.value = True
            Case OTHER_TYPE
               optOther.value = True
         End Select

         txtChequeDate.Text = mCArray.data(grdData.row, COL_RVCheque.CHEQUE_DATE)
         txtMoney.Text = Unformat_Money(mCArray.data(grdData.row, COL_RVCheque.MONEY_AMT))
         txtChequeNo.Text = mCArray.data(grdData.row, COL_RVCheque.CHEQUE_NO)
         txtTransDate.Text = mCArray.data(grdData.row, COL_RVCheque.TRANS_DATE)
                  
         If sMoney_type = OTHER_TYPE Then
            txtDetail.Text = mCArray.data(grdData.row, COL_RVCheque.ADD_SUB_LIST)
            If iMode = edit Or iMode = Add Then
               txtDetail.Locked = False
               txtMoney.Locked = False
               cmdEditDetai.Enabled = True
            Else
               txtDetail.Locked = True
               txtMoney.Locked = True
               cmdEditDetai.Enabled = False
            End If
         Else
            txtDetail.Text = ""
            txtDetail.Locked = True
            txtMoney.Locked = True
         End If
      End If
   Else
         txtChequeDate.Text = ""
         txtMoney.Text = ""
         txtChequeNo.Text = ""
         txtTransDate.Text = ""
         txtDetail.Text = ""
         optCash.value = True
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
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
