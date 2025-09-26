VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS232 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7530
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7530
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์แบบ EF24"
      Height          =   375
      Left            =   30
      TabIndex        =   12
      Top             =   6660
      Width           =   1545
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6660
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11720
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   90
         TabIndex        =   13
         Top             =   3390
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   794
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
      Begin GridEX20.GridEX grdData1 
         Height          =   2040
         Left            =   90
         TabIndex        =   23
         Top             =   1290
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   3598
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
         FormatStyle(1)  =   "frmACCS232.frx":0000
         FormatStyle(2)  =   "frmACCS232.frx":015C
         FormatStyle(3)  =   "frmACCS232.frx":020C
         FormatStyle(4)  =   "frmACCS232.frx":02C0
         FormatStyle(5)  =   "frmACCS232.frx":0398
         FormatStyle(6)  =   "frmACCS232.frx":0450
         FormatStyle(7)  =   "frmACCS232.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS232.frx":0550
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1080
         Left            =   90
         TabIndex        =   14
         Top             =   180
         Width           =   11535
         Begin EMS.ComboSelect cboCreditorName 
            Height          =   315
            Left            =   6420
            TabIndex        =   47
            Top             =   600
            Width           =   3540
            _ExtentX        =   6244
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   2325
            TabIndex        =   25
            Top             =   597
            Width           =   375
         End
         Begin VB.ComboBox cboBailType 
            Height          =   315
            ItemData        =   "frmACCS232.frx":0728
            Left            =   4260
            List            =   "frmACCS232.frx":072A
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   240
            Width           =   4260
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   315
            Left            =   10155
            TabIndex        =   16
            Top             =   570
            Width           =   1185
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   315
            Left            =   10155
            TabIndex        =   15
            Top             =   210
            Width           =   1185
         End
         Begin EMS.SmartTextBox txtBudgetyear 
            Height          =   315
            Left            =   1980
            TabIndex        =   17
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2730
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   600
            Width           =   2820
            _ExtentX        =   4974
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
            Height          =   300
            Left            =   1620
            TabIndex        =   27
            Top             =   607
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหนี้ของหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   22
            Top             =   660
            Width           =   1410
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภท"
            Height          =   195
            Left            =   3555
            TabIndex        =   21
            Top             =   300
            Width           =   555
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหนี้ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   20
            Top             =   300
            Width           =   1770
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อเจ้าหนี้"
            Height          =   195
            Left            =   5685
            TabIndex        =   19
            Top             =   660
            Width           =   660
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   2
         Top             =   6140
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ADMIN"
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
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   90
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ADMIN"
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
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   6
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Index           =   1
            Left            =   2760
            TabIndex        =   5
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   4
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   3
            Top             =   120
            Width           =   675
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00C0C0FF&
         Height          =   2325
         Index           =   0
         Left            =   90
         TabIndex        =   28
         Top             =   3840
         Width           =   11505
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1530
            Style           =   2  'Dropdown List
            TabIndex        =   54
            Top             =   1500
            Width           =   2805
         End
         Begin VB.CommandButton cmdSaveCreditor 
            Caption         =   "บันทึก"
            Height          =   315
            Left            =   8880
            TabIndex        =   50
            Top             =   1950
            Width           =   1185
         End
         Begin VB.CommandButton cmdCancelCreditor 
            Caption         =   "ยกเลิก"
            Height          =   315
            Left            =   10170
            TabIndex        =   49
            Top             =   1950
            Width           =   1185
         End
         Begin VB.CommandButton cmdEditCreditor 
            Caption         =   "แก้ไข"
            Height          =   315
            Left            =   180
            TabIndex        =   48
            Top             =   1950
            Width           =   1185
         End
         Begin EMS.SmartTextBox txtCrtAmt 
            Height          =   315
            Left            =   9600
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   510
            Width           =   1725
            _ExtentX        =   3043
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
         Begin EMS.SmartTextBox txtCreditorOrg 
            Height          =   315
            Left            =   1530
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   180
            Width           =   3900
            _ExtentX        =   6879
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
         Begin EMS.SmartTextBox txtRpCrtAmt 
            Height          =   315
            Left            =   9600
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   840
            Width           =   1725
            _ExtentX        =   3043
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
         Begin EMS.SmartTextBox txtCreditorName 
            Height          =   315
            Left            =   1530
            TabIndex        =   32
            Top             =   510
            Width           =   3900
            _ExtentX        =   6879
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
         Begin EMS.SmartTextBox txtCreditorAddr 
            Height          =   645
            Left            =   1530
            TabIndex        =   33
            Top             =   840
            Width           =   6060
            _ExtentX        =   10689
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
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
         Begin EMS.SmartTextBox txtCreditorBudgetYear 
            Height          =   315
            Left            =   9600
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   180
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
         Begin EMS.SmartTextBox txtCfCrtAmt 
            Height          =   315
            Left            =   9600
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   1170
            Width           =   1725
            _ExtentX        =   3043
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
         Begin EMS.SmartTextBox txtBalanceAmt 
            Height          =   315
            Left            =   9600
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   1500
            Width           =   1725
            _ExtentX        =   3043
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
         Begin MSMask.MaskEdBox mskBookNo 
            Height          =   315
            Left            =   5760
            TabIndex        =   56
            Top             =   1500
            Width           =   1830
            _ExtentX        =   3228
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin VB.Label lblBookNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บัญชีธนาคาร"
            Height          =   195
            Left            =   4440
            TabIndex        =   57
            Top             =   1500
            Width           =   1260
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ธนาคาร"
            Height          =   195
            Left            =   930
            TabIndex        =   55
            Top             =   1530
            Width           =   555
         End
         Begin VB.Label lblCreditorName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อเจ้าหนี้"
            Height          =   195
            Left            =   825
            TabIndex        =   44
            Top             =   525
            Width           =   660
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จ่ายคืนแล้วทั้งสิ้น"
            Height          =   195
            Left            =   8370
            TabIndex        =   43
            Top             =   840
            Width           =   1185
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมเงินประกันที่รับมาทั้งสิ้น"
            Height          =   195
            Left            =   7635
            TabIndex        =   42
            Top             =   510
            Width           =   1920
         End
         Begin VB.Label lblCreditorAddr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่เจ้าหนี้"
            Height          =   195
            Left            =   720
            TabIndex        =   41
            Top             =   855
            Width           =   765
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหนี้ประจำปีงบประมาณ"
            Height          =   195
            Left            =   7785
            TabIndex        =   40
            Top             =   180
            Width           =   1770
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหนี้ของหน่วยงาน"
            Height          =   195
            Left            =   75
            TabIndex        =   39
            Top             =   180
            Width           =   1410
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยึดได้ทั้งสิ้น"
            Height          =   195
            Left            =   8760
            TabIndex        =   38
            Top             =   1200
            Width           =   795
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "คงเหลือทั้งสิ้น"
            Height          =   195
            Left            =   8625
            TabIndex        =   37
            Top             =   1500
            Width           =   930
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00C0E0FF&
         Height          =   2430
         Index           =   1
         Left            =   60
         TabIndex        =   11
         Top             =   3600
         Width           =   11500
         Begin VB.CommandButton cmdAdd 
            Caption         =   "บันทึกยึด/คืนเงินประกัน"
            Height          =   375
            Left            =   120
            TabIndex        =   53
            Top             =   1980
            Width           =   2055
         End
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียด"
            Height          =   375
            Left            =   2190
            TabIndex        =   52
            Top             =   1980
            Width           =   1485
         End
         Begin VB.CommandButton cmdDetailAccount 
            Caption         =   "รายละเอียดการลงบัญชี"
            Height          =   375
            Left            =   3690
            TabIndex        =   51
            Top             =   1980
            Width           =   1905
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1470
            Style           =   2  'Dropdown List
            TabIndex        =   45
            Top             =   150
            Width           =   975
         End
         Begin GridEX20.GridEX grdData2 
            Height          =   1440
            Left            =   120
            TabIndex        =   24
            Top             =   510
            Width           =   11235
            _ExtentX        =   19817
            _ExtentY        =   2540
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
            FormatStyle(1)  =   "frmACCS232.frx":072C
            FormatStyle(2)  =   "frmACCS232.frx":0888
            FormatStyle(3)  =   "frmACCS232.frx":0938
            FormatStyle(4)  =   "frmACCS232.frx":09EC
            FormatStyle(5)  =   "frmACCS232.frx":0AC4
            FormatStyle(6)  =   "frmACCS232.frx":0B7C
            FormatStyle(7)  =   "frmACCS232.frx":0C5C
            ImageCount      =   0
            PrinterProperties=   "frmACCS232.frx":0C7C
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะเงินประกัน"
            Height          =   195
            Left            =   150
            TabIndex        =   46
            Top             =   210
            Width           =   1230
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10520
      TabIndex        =   0
      Top             =   6660
      Width           =   1185
   End
End
Attribute VB_Name = "frmACCS232"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCS232"
Private Const SCREEN_ID = "ACCS232"
Private Const TITLE_NAME = "ทะเบียนคุมเจ้าหนี้เงินหลักประกันสู้ราคา / เงินประกันสัญญาอื่นๆ"

Private Enum COL
   seq = 0
   CREDITOR_NAME
   CREDITOR_ADDR
   CRT_AMT
   RE_CRT_AMT
   BALANCE_AMT
   create_user
   create_datetime
   update_user
   update_datetime
   CREDITOR_ID
   BUDGET_YEAR
   RP_CRT_AMT
   CF_CRT_AMT
   BOOK_NO
   BANK_ID
   count
End Enum

Private Enum COL_2
   CRT_BUDGET_YEAR
   doc_date
   doc_no
   BAIL_TYPE
   status
   REF_DOC_NO
   REC_AMT
   CRT_AMT
   REC_NAME
   CRT_BAIL_RE_ID
   WD_ID
   RCP_ID
   count
End Enum

Private Const MENU_NAME_0 = "รายละเอียดบัญชีย่อยเจ้าหนี้"
Private Const MENU_NAME_1 = "ข้อมูลบัญชีย่อยเจ้าหนี้"
Private mCOll_1 As Collection
Private mCOll_2 As Collection
Private mCOll_3 As Collection
Private mClsOrg As clsOrg
Private mCreaditor() As CreditorType
Private mGridEX1 As CGridEX
Private mArray1 As CgrdArray
Private mGridEX2 As CGridEX
Private mArray2 As CgrdArray
Private iMode As Enum_ScrMode
Private iCreditorMode As Enum_ScrMode
Private bFromLoad As Boolean
Private flag204 As Boolean
Private sWdId As String
Private mCreditorId As String
Private mCBank As CgrdArray

Private WithEvents mFrmACCS233 As frmACCS233
Attribute mFrmACCS233.VB_VarHelpID = -1


'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cboBailType_Click()
On Error GoTo ErrHandle

   Call ChangeCondition
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBailType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCreditorName_Click()
On Error GoTo ErrHandle

   Call ChangeCondition
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreditorName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle
   Call OnCboStatusChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   Call OnCboStatusChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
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

   Call OnGoto233
   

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call mLock.LockFilling

   Call ClearField(True)
   mLock.UnlockUI
   If txtBudgetYear.Enabled Then
      txtBudgetYear.SetFocus
   End If
   
BEFORE_EXIT:
   Call mLock.UnLockFilling
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle


   Dim frm As frmACCS233
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS233
   
   If cboBailType.Text = "คืน" Then
       frm.pBailType = "RP"
   ElseIf cboBailType.Text = "ยึด" Then
      frm.pBailType = "CF"
   End If
   
   frm.pCreditorAddr = txtCreditorAddr.Text
   frm.pCreditorName = txtCreditorName.Text
   frm.pBudgetYear = txtBudgetYear.Text
   frm.pOrgID = mskOrgCode.tag
   frm.pCrtId = mArray1(grdData1.Row, COL.CREDITOR_ID)
   frm.pCrtReId = mArray2(grdData2.Row, COL_2.CRT_BAIL_RE_ID)
   frm.pImode = Ready
   
   Call Openform_Child(frm, frmMain.hwnd)
   
   
BEFORE_EXIT:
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

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If cboStatus.listindex = 0 Then
    If Not frm.SelectCancel Then
         Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A203"
         frm2.P_DOC_ID = mArray2(grdData2.Row, COL_2.RCP_ID)
         frm2.P_SERVICE_OPTION = frm.serviceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 Else
      If Not frm.SelectCancel Then
         Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         If Not mArray2(grdData2.Row, COL_2.WD_ID) = "" Then
            frm2.P_DOC_TYPE = "A207"
            frm2.P_DOC_ID = mArray2(grdData2.Row, COL_2.WD_ID)
         Else
            frm2.P_DOC_TYPE = "A209"
            frm2.P_DOC_ID = mArray2(grdData2.Row, COL_2.CRT_BAIL_RE_ID)
         End If
         frm2.P_SERVICE_OPTION = frm.serviceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
  End If
   
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditCreditor_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetCreditorMode(edit)
   
   mLock.UnlockUI
   Call CtrlSetFocus(txtCreditorName)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditCreditor_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveCreditor_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateCreditor Then
      GoTo BEFORE_EXIT
   End If
   
   mCreditorId = mArray1(grdData1.Row, COL.CREDITOR_ID)
   If Not A2_UpdCreditor Then
      GoTo BEFORE_EXIT
   End If
   
   Call GetData
   
   grdData1.Row = mArray1.FindItem(COL.CREDITOR_ID, mCreditorId)
   Call CtrlSetFocus(grdData1)
   Call SetCreditorMode(Ready)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveCreditor_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelCreditor_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call GetData
   Call SetCreditorMode(Ready)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelCreditor_Click")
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
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName, mClsOrg)
   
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

Private Sub OnGoto233()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS233
   Set frm = New frmACCS233
'ประเภทรายการ
'RP = คืนเงินประกัน
'CF = ยึดเงินประกัน

   If cboBailType.Text = "คืน" Then
       frm.pBailType = "RP"
   ElseIf cboBailType.Text = "ยึด" Then
      frm.pBailType = "CF"
   End If
    
   frm.pCreditorAddr = txtCreditorAddr.Text
   frm.pCreditorName = txtCreditorName.Text
   frm.pBudgetYear = txtBudgetYear.Text
   frm.pOrgID = mskOrgCode.tag
   frm.pCrtId = mArray1(grdData1.Row, COL.CREDITOR_ID)
   frm.pCrtReId = mArray2(grdData2.Row, COL_2.CRT_BAIL_RE_ID)
   frm.pImode = Add
   
   Call Openform_Child(frm, frmMain.hwnd)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGoto233")
   err.Raise gErrhandler.LastErrNo, "OnGoto233", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim errcode As Long
   Dim mclsRep As clsReport

   
   
   Load frmPreview
   Set mclsRep = New clsRptACCF224
   Set mclsRep.VSPrinter = frmPreview.mSVSP
   
   Call mclsRep.AddParam(mArray1(grdData1.Row, COL.CREDITOR_ID), "CREDITOR_ID")
   Call mclsRep.AddParam(txtBudgetYear.Text, "BUDGET_YEAR")
   If Not mclsRep.Previews(errcode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   Call GetData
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

Private Function GetBailTypeName(sData As String) As String
On Error GoTo ErrHandle

   Select Case sData
      Case "": GetBailTypeName = ""
      Case "EQ": GetBailTypeName = "เงินหลักประกันสู้ราคาขายทอดตลาด เครื่องจักร"
      Case "PT": GetBailTypeName = "เงินหลักประกันสู้ราคาขายทอดตลาด พัสดุชำรุด"
      Case "AT": GetBailTypeName = "เงินประกันสัญญาอื่นๆ"
      Case "CE": GetBailTypeName = "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำนักงาน"
      Case "CB": GetBailTypeName = "เงินหลักประกันสู้ราคาขายทอดตลาด อาคาร / สำนักงาน"
      Case "SV": GetBailTypeName = "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำรวจ"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBailTypeName")
   err.Raise gErrhandler.LastErrNo, "GetBailTypeName", gErrhandler.LastErrMsg
End Function

Private Function A2_LstCreditorBailDTL() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim tmpArray As CgrdArray
   Dim tmpArray2 As CgrdArray
   Dim sBailType As String
   Dim sCreditorId As String
   Dim RowCount As Long
   Dim rowcount2 As Long
   Dim tmpBailType As String
   Dim sDohNo As String
   Dim pdata() As String
   Dim i As Long
   Dim j As Long
   
   mArray1.Clear
   Set mCOll_1 = New Collection
   Set mCOll_2 = New Collection
   Set mCOll_3 = New Collection
   Set tmpArray = New CgrdArray
   Set tmpArray2 = New CgrdArray
   Call tmpArray.Init(COL_2.count)
   Call tmpArray2.Init(COL_2.count)
   
   mArray2.Clear
   mGridEX2.Rebind
   Select Case cboBailType.listindex
      Case 0: sBailType = ""
      Case 1: sBailType = "EQ"  'เงินหลักประกันสู้ราคาขายทอดตลาด เครื่องจักร
      Case 2: sBailType = "PT" 'เงินหลักประกันสู้ราคาขายทอดตลาด พัสดุ
      Case 3: sBailType = "AT"  'เงินประกันสัญญาอื่นๆ
      Case 4: sBailType = "CE"  ' เงินหลักประกันสู้ราคาขายทอดคลาด ครุภัณฑ์สำนักงาน
      Case 5: sBailType = "CB"  'เงินหลักประกันสู้ราคาขายทอดตลาด อาคารสำนักงาน
      Case 6: sBailType = "SV"  ' เงินหลักประกันสู้ราคาขายทอดคลาด ครุภัณฑ์สำรวจ
   End Select
   
   If cboCreditorName.listindex >= 0 Then
      sCreditorId = mCreaditor(cboCreditorName.listindex).id
   Else
      sCreditorId = ""
   End If
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", sCreditorId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", sBailType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_LstCreditorBailDTL", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   For i = 0 To RowCount - 1
      ReDim pdata(0 To COL.count) As String
      Call cls.SetValue(i, "RECORD")
      pdata(COL.seq) = i + 1
      pdata(COL.CREDITOR_ID) = cls.GetValue(i)
      pdata(COL.BUDGET_YEAR) = cls.GetValue(i)
      pdata(COL.CREDITOR_NAME) = cls.GetValue(i)
      pdata(COL.CRT_AMT) = Format_Money(cls.GetValue(i))
      pdata(COL.RE_CRT_AMT) = Format_Money(cls.GetValue(i))
      pdata(COL.BALANCE_AMT) = Format_Money(cls.GetValue(i))
      pdata(COL.CREDITOR_ADDR) = cls.GetValue(i)
      pdata(COL.create_user) = cls.GetValue(i)
      pdata(COL.create_datetime) = ThaiDate(cls.GetValue(i))
      pdata(COL.update_user) = cls.GetValue(i)
      pdata(COL.update_datetime) = ThaiDate(cls.GetValue(i))
      
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "RC_1[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL.count, rcode)
      For j = 0 To rowcount2 - 1
         Call cls2.SetValue(j, "REC_1[" & i & "]")
         pdata(COL.CREDITOR_NAME) = cls2.GetValue(j)
         pdata(COL.CREDITOR_ADDR) = cls2.GetValue(j)
         pdata(COL.BUDGET_YEAR) = cls2.GetValue(j)
         pdata(COL.CRT_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL.RP_CRT_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL.CF_CRT_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL.BALANCE_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL.BANK_ID) = cls2.GetValue(j)
         pdata(COL.BOOK_NO) = Format_BookBankNo(cls2.GetValue(j))
      Next j
      mArray1.Add pdata
      
      '-----------------------------/* แสดงข้อมูลบัญชีย่อย เจ้าหนี้รับ*/ ----------------------------------

      Set tmpArray = New CgrdArray
      Set tmpArray2 = New CgrdArray
      Call tmpArray.Init(COL_2.count)
      Call tmpArray2.Init(COL_2.count)
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "RC_2[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_2.count, rcode)
      For j = 0 To rowcount2 - 1
         ReDim pdata(0 To COL_2.count) As String
         Call cls2.SetValue(j, "REC_2[" & i & "]")
         
         pdata(COL_2.CRT_BAIL_RE_ID) = cls2.GetValue(j)
         pdata(COL_2.CRT_BUDGET_YEAR) = cls2.GetValue(j)
         pdata(COL_2.doc_date) = ThaiDate(cls2.GetValue(j))
         pdata(COL_2.doc_no) = cls2.GetValue(j)
         pdata(COL_2.status) = cls2.GetValue(j)
         pdata(COL_2.REF_DOC_NO) = cls2.GetValue(j)
         pdata(COL_2.REC_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL_2.REC_NAME) = cls2.GetValue(j)
         tmpBailType = GetBailTypeName(cls2.GetValue(j))
         pdata(COL_2.RCP_ID) = cls2.GetValue(j)
         sDohNo = cls2.GetValue(j)
         pdata(COL_2.BAIL_TYPE) = tmpBailType & IIf(sDohNo <> "", " ของเครื่องจักรกลหมายเลข " & Format_Machine(sDohNo), "")
         tmpArray.Add pdata
      Next j
      Call CloneMarray(tmpArray, tmpArray2)
      mCOll_1.Add tmpArray2
      
      '-----------------------------/* แสดงข้อมูลบัญชีย่อย เจ้าหนี้คืน*/ ----------------------------------
      Set tmpArray = New CgrdArray
      Set tmpArray2 = New CgrdArray
      Call tmpArray.Init(COL_2.count)
      Call tmpArray2.Init(COL_2.count)
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "RC_3[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_2.count, rcode)
      For j = 0 To rowcount2 - 1
         ReDim pdata(0 To COL_2.count) As String
         Call cls2.SetValue(j, "REC_3[" & i & "]")
         pdata(COL_2.CRT_BAIL_RE_ID) = cls2.GetValue(j)
         pdata(COL_2.CRT_BUDGET_YEAR) = cls2.GetValue(j)
         pdata(COL_2.doc_date) = ThaiDate(cls2.GetValue(j))
         pdata(COL_2.doc_no) = cls2.GetValue(j)
         pdata(COL_2.status) = cls2.GetValue(j)
         pdata(COL_2.REF_DOC_NO) = cls2.GetValue(j)
         pdata(COL_2.REC_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL_2.CRT_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL_2.REC_NAME) = cls2.GetValue(j)
         tmpBailType = GetBailTypeName(cls2.GetValue(j))
         pdata(COL_2.WD_ID) = cls2.GetValue(j)
         pdata(COL_2.RCP_ID) = cls2.GetValue(j)
         sDohNo = cls2.GetValue(j)
         pdata(COL_2.BAIL_TYPE) = tmpBailType & IIf(sDohNo <> "", " ของเครื่องจักรกลหมายเลข " & Format_Machine(sDohNo), "")
         tmpArray.Add pdata
      Next j
      Call CloneMarray(tmpArray, tmpArray2)
      mCOll_2.Add tmpArray2
      
      
      '-----------------------------/* แสดงข้อมูลบัญชีย่อย เจ้าหนี้ยึด*/ ----------------------------------
      Set tmpArray = New CgrdArray
      Set tmpArray2 = New CgrdArray
      Call tmpArray.Init(COL_2.count)
      Call tmpArray2.Init(COL_2.count)
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "RC_4[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_2.count, rcode)
      For j = 0 To rowcount2 - 1
         ReDim pdata(0 To COL_2.count) As String
         Call cls2.SetValue(j, "REC_4[" & i & "]")
         pdata(COL_2.CRT_BAIL_RE_ID) = cls2.GetValue(j)
         pdata(COL_2.CRT_BUDGET_YEAR) = cls2.GetValue(j)
         pdata(COL_2.doc_date) = ThaiDate(cls2.GetValue(j))
         pdata(COL_2.doc_no) = cls2.GetValue(j)
         pdata(COL_2.status) = cls2.GetValue(j)
         pdata(COL_2.REF_DOC_NO) = cls2.GetValue(j)
         pdata(COL_2.REC_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL_2.CRT_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL_2.REC_NAME) = cls2.GetValue(j)
         tmpBailType = GetBailTypeName(cls2.GetValue(j))
         pdata(COL_2.WD_ID) = cls2.GetValue(j)
         pdata(COL_2.RCP_ID) = cls2.GetValue(j)
         sDohNo = cls2.GetValue(j)
         pdata(COL_2.BAIL_TYPE) = tmpBailType & IIf(sDohNo <> "", " ของเครื่องจักรกลหมายเลข " & Format_Machine(sDohNo), "")
         tmpArray.Add pdata
      Next j
      Call CloneMarray(tmpArray, tmpArray2)
      mCOll_3.Add tmpArray2
      
   Next i
   
   A2_LstCreditorBailDTL = True
   
BEFORE_EXIT:
   mGridEX1.Rebind
   Set tmpArray = Nothing
   Set tmpArray2 = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set tmpArray = Nothing
   Set tmpArray2 = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstCreditorBailDTL")
   err.Raise gErrhandler.LastErrNo, "A2_LstCreditorBailDTL", gErrhandler.LastErrMsg
End Function

Public Sub RefreshData(Optional cboListindex As Long = 2)
On Error GoTo ErrHandle

   If Not A2_LstCreditorBailDTL Then
      Call SetIMode(Initial)
      GoTo BEFORE_EXIT
   End If
   
   Call SetIMode(Ready)
   Call FocusGrid(cboListindex)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshData")
   err.Raise gErrhandler.LastErrNo, "RefreshData", gErrhandler.LastErrMsg
End Sub

Private Sub GetData()
On Error GoTo ErrHandle
   
   Call mLock.LockFilling
   If Not A2_LstCreditorBailDTL Then
      Call SetIMode(Initial)
      GoTo BEFORE_EXIT
   End If
   
   Call SetIMode(Ready)
   
   Call mLock.UnLockFilling
   Call FocusGrid
   
BEFORE_EXIT:
   Call mLock.UnLockFilling
   mLock.UnlockUI
   If txtBudgetYear.Enabled Then
      txtBudgetYear.SetFocus
   End If
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "Getdata")
   err.Raise gErrhandler.LastErrNo, "Getdata", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   Call Refresh_Tab_Control(Me)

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdAdd.tag = "ADD"
   cmdDetail.tag = "DETAIL"
   cmdPrint.tag = "PRINT"
   cmdEditCreditor.tag = "EDIT"
   Call InitForm_Style(Me, True, True)
   
   bFromLoad = True
   
   Call SetUI
   SendKeys "{Tab}"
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

Private Sub Set_TabMenu()
On Error GoTo ErrHandle
   Dim i As Long
   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
   End With
   
   Call stbMainMenu.ZOrder(1)
   
   For i = 0 To FrameTab.count - 1
      With FrameTab(i)
         .Width = grdData1.Width
         .Height = 2400
         .Top = 3740
         .Left = grdData1.Left
         .BackColor = COLOR_TAB_PANEL
         .BorderStyle = 1
         .Caption = ""
      End With
   Next i
   

   stbMainMenu.ShowMenu
   Call stbMainMenu.Click_Tab(0)
       
       
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mArray1.ItemCount > 0 Then
      mArray1.Clear
      mGridEX1.Rebind
   End If
   
   If mArray2.ItemCount > 0 Then
      mArray2.Clear
      mGridEX2.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional bClearCOndition As Boolean = False)
On Error GoTo ErrHandle
   Dim ctl As control
   
   Call mLock.LockFilling
   
   For Each ctl In Me.Controls
      If ctl.name = mskOrgCode.name Or ctl.name = txtOrgName.name _
         Or ctl.name = txtBudgetYear.name Or ctl.name = cboBailType.name _
         Or ctl.name = cboCreditorName.name Then
         
         If bClearCOndition Then Call ClearControlData(ctl)
         
      Else
         Call ClearControlData(ctl)
      End If
   Next ctl
   
   Call ClearGrid
   If bClearCOndition Then
      Call SetDefaultControl
   End If
   
   Call mLock.UnLockFilling
   Call OnCboStatusChange
   
BEFORE_EXIT:
   Call mLock.UnLockFilling
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub OnOrgChange()
On Error GoTo ErrHandle
   
   Call LoadCboSelectCreditorName(cboCreditorName, mCreaditor, mskOrgCode.tag, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOrgChange")
   err.Raise gErrhandler.LastErrNo, "OnOrgChange", gErrhandler.LastErrMsg
End Sub

Private Sub DefaultOrg()
On Error GoTo ErrHandle

   Set mClsOrg = New clsOrg
   

   mskOrgCode.Text = Format_Org(gUser.org_fullcode)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   txtBudgetYear.Text = gUser.Default_Budget_Year
   
   If Not gUser.IsOrgCenter Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
   Call OnOrgChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultORG")
   err.Raise gErrhandler.LastErrNo, "DefaultORG", gErrhandler.LastErrMsg
End Sub


Private Sub SetDefaultControl()
On Error GoTo ErrHandle
   mskBookNo.Mask = gConstAccountFormat
   mskBookNo.Text = gConstAccount
   If cboBailType.ListCount > 0 Then cboBailType.listindex = 0
   If cboStatus.ListCount > 0 Then cboStatus.listindex = 0
   txtBudgetYear.Text = gUser.Default_Budget_Year
   Call DefaultOrg
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub

Private Sub LoadCbo()
On Error GoTo ErrHandle
   
   
   cboBailType.Clear
   cboBailType.AddItem "ทั้งหมด"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด เครื่องจักร"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด พัสดุชำรุด"
   cboBailType.AddItem "เงินประกันสัญญาอื่นๆ"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำนักงาน"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด อาคาร / สำนักงาน"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำรวจ"
   cboBailType.listindex = 0
   
   cboStatus.Clear
   cboStatus.AddItem "รับ"
   cboStatus.AddItem "คืน"
   cboStatus.AddItem "ยึด"
   cboStatus.listindex = 0

   LoadCboBank cboBank, mCBank

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCbo")
   err.Raise gErrhandler.LastErrNo, "LoadCbo", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, "เจ้าหนี้ของหน่วยงาน", True) Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
     
   If Not AccValidate_BudgetYear(txtBudgetYear.Text, "เจ้าหนี้ประจำปีงบประมาณ", True) Then
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer

   Call InitGrid1
   Call InitGrid2
   Call Set_TabMenu
   Call LoadCbo
    i = 0
   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, 4)
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdOrg, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetCtrlProperty(cboBailType, i)
   Call SetCtrlProperty(cboCreditorName, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData1, i)
   Call SetCtrlProperty(stbMainMenu, i)
   Call SetSmartTextBoxProperty(txtCreditorName, i, , , 100)
   Call SetSmartTextBoxProperty(txtCreditorAddr, i, , , 250)
   Call SetCtrlProperty(cboBank, i)
   Call SetCtrlProperty(mskBookNo, i)
   Call SetCtrlProperty(cmdEditCreditor, i)
   Call SetCtrlProperty(cmdSaveCreditor, i)
   Call SetCtrlProperty(cmdCancelCreditor, i)
   Call SetCtrlProperty(cboStatus, i)
   Call SetCtrlProperty(grdData2, i)
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdDetail, i)
   Call SetCtrlProperty(cmdPrint, i)
   Call SetCtrlProperty(cmdExit, i)
   
   Call SetIMode(Initial)
   Call SetDefaultControl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mArray1 = Nothing
   Set mArray2 = Nothing
   Set mGridEX1 = Nothing
   Set mGridEX2 = Nothing
   Set mLock = Nothing
   Set mCOll_1 = Nothing
   Set mCOll_2 = Nothing
   Set mCOll_3 = Nothing
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData1_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
      
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData2_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

      If cboStatus.Text = "คืน" Then
         Dim Row As Long
         Row = grdData2.Row
         If Row <= 0 Or mArray2.ItemCount <= 0 Then GoTo BEFORE_EXIT
         
         sWdId = mArray2(Row, COL_2.WD_ID)
         
         If sWdId <> "" Then
            cmdDetail.Enabled = False
         Else
            cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
         End If
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub mFrmACCS233_Refresh()
On Error GoTo ErrHandle
   Call GetData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mFrmACCS233_Refresh")
   err.Raise gErrhandler.LastErrNo, "mFrmACCS233_Refresh", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   Set mClsOrg = New clsOrg
   ReDim mCreaditor(0) As CreditorType
   mskOrgCode.tag = ""
   txtOrgName.Text = ""
   cboCreditorName.Clear
   Call ChangeCondition
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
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
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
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
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Set mClsOrg = New clsOrg
   If Not GetOrg_Acc(mClsOrg, mskOrgCode) Then GoTo BEFORE_EXIT
   txtOrgName.Text = mClsOrg.org_name
   
   Call OnOrgChange
   
BEFORE_EXIT:
   mLock.UnlockUI
   mskOrgCode.SetFocus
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

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle

   Dim i As Long
   
   For i = 0 To FrameTab.count - 1
      FrameTab(i).Visible = False
   Next i
   FrameTab(Index).Visible = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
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

Private Sub InitGrid1()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mGridEX1 = New CGridEX
   Set mArray1 = New CgrdArray

   Call Grid_Init_Default(grdData1, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเจ้าหนี้", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ที่อยู่เจ้าหนี้", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่รับ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด/คืน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงเหลือ", 4, jgexAlignRight)


   m_TotalWidth = 15

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 480)
   

   Call mArray1.Init(COL.count)
   Call mGridEX1.InitObject(grdData1, mArray1, , False)

   mGridEX1.AutoSortColumn = False
   mGridEX1.NotColumnResize = True
   grdData1.AllowEdit = False
   grdData1.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub EnableCondition(bVal As Boolean)
On Error GoTo ErrHandle
      
   mskOrgCode.Enabled = bVal
   cmdOrg.Enabled = bVal
   txtBudgetYear.Locked = Not bVal
   cboBailType.Enabled = bVal
   cboCreditorName.Enabled = bVal
   If Not gUser.IsOrgCenter Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableCondition")
   err.Raise gErrhandler.LastErrNo, "EnableCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ChangeCondition()
On Error GoTo ErrHandle
   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call SetIMode(Initial, False)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeCondition")
   err.Raise gErrhandler.LastErrNo, "ChangeCondition", gErrhandler.LastErrMsg
End Sub

Private Sub SetIMode(sMode As Enum_ScrMode, Optional bClearCOndition As Boolean = False)
On Error GoTo ErrHandle
   
   iMode = sMode
   Call SetMode(Me, sMode)
   
   stbMainMenu.Enabled = True
   cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
   
   Select Case sMode
      Case Initial
            OnCboStatusChange
            cmdAdd.Visible = False
            Call ClearField(bClearCOndition)
            EnableCondition (True)
            cboStatus.Enabled = False
            cmdDetailAccount.Visible = False
            cmdDetailAccount.Enabled = False
            Call SetCreditorMode(Initial)
            
      Case Add, edit
            cboStatus.Enabled = False
            EnableCondition (False)
            cmdDetailAccount.Visible = False
            cmdDetailAccount.Enabled = False
            Call SetCreditorMode(Initial)
            
      Case Ready
            cboStatus.Enabled = True
            EnableCondition (True)
            cmdDetailAccount.Visible = True
            cmdDetailAccount.Enabled = True
            Call SetCreditorMode(Ready)
       
             
   End Select
   
   If gUser.ORG_ID <> mskOrgCode.tag Then
      cmdAdd.Visible = False
      cmdDetail.Visible = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetIMode")
   err.Raise gErrhandler.LastErrNo, "SetIMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetCreditorMode(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   iCreditorMode = sMode
   Select Case iCreditorMode
      Case Initial
         grdData1.Enabled = True
         stbMainMenu.Enabled = True
         lblCreditorName.ForeColor = CONST_TEXT_BLACK
         txtCreditorName.Locked = True
         lblCreditorAddr.ForeColor = CONST_TEXT_BLACK
         txtCreditorAddr.Locked = True
         lblBank.ForeColor = CONST_TEXT_BLACK
         cboBank.Enabled = False
         lblBookNo.ForeColor = CONST_TEXT_BLACK
         mskBookNo.Enabled = False
         cmdEditCreditor.Visible = False
         cmdSaveCreditor.Visible = False
         cmdCancelCreditor.Visible = False
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         
      Case Ready
         grdData1.Enabled = True
         stbMainMenu.Enabled = True
         lblCreditorName.ForeColor = CONST_TEXT_BLACK
         txtCreditorName.Locked = True
         lblCreditorAddr.ForeColor = CONST_TEXT_BLACK
         txtCreditorAddr.Locked = True
         lblBank.ForeColor = CONST_TEXT_BLACK
         cboBank.Enabled = False
         lblBookNo.ForeColor = CONST_TEXT_BLACK
         mskBookNo.Enabled = False
         cmdEditCreditor.Visible = True
         cmdEditCreditor.Enabled = cBoolTag(cmdEditCreditor.tag)
         cmdSaveCreditor.Visible = False
         cmdCancelCreditor.Visible = False
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      
      Case edit
         grdData1.Enabled = False
         stbMainMenu.Enabled = False
         lblCreditorName.ForeColor = CONST_TEXT_BLUE
         txtCreditorName.Locked = False
         lblCreditorAddr.ForeColor = CONST_TEXT_BLUE
         txtCreditorAddr.Locked = False
         lblBank.ForeColor = CONST_TEXT_BLACK
         cboBank.Enabled = True
         lblBookNo.ForeColor = CONST_TEXT_BLACK
         mskBookNo.Enabled = True
         cmdEditCreditor.Visible = True
         cmdEditCreditor.Enabled = False
         cmdSaveCreditor.Visible = True
         cmdSaveCreditor.Enabled = True
         cmdCancelCreditor.Visible = True
         cmdCancelCreditor.Enabled = True
         cmdPrint.Enabled = False
                      
   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCreditorMode")
   err.Raise gErrhandler.LastErrNo, "SetCreditorMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mGridEX2 = New CGridEX
   Set mArray2 = New CgrdArray

   Call Grid_Init_Default(grdData2, True, True, True)

   If cboStatus.Text = "ยึด" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่ยึด", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ยึด", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จ", 3, jgexAlignLeft, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเงินประกัน", 3, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาอ้างอิง", 3, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่รับ", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 5, jgexAlignLeft, , , False)
   ElseIf cboStatus.Text = "คืน" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่คืน", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่คืน", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จ / เอกสารถอนคืนเงิน", 5, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเงินประกัน", 3, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 3, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่รับ", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่คืน", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 4, jgexAlignLeft, , , False)
   ElseIf cboStatus.Text = "รับ" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่รับ", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับ", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 3, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 5, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเงินประกัน", 3, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาอ้างอิง", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่รับ", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด", 3, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้รับเงิน", 5, jgexAlignLeft, , , False)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่รับ", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับ", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 3, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเงินประกัน", 3, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 5, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่รับ", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด", 3, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้รับเงิน", 5, jgexAlignLeft, , , False)
   End If
   m_TotalWidth = 30

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)


   Call mArray2.Init(COL_2.count)
   Call mGridEX2.InitObject(grdData2, mArray2, , False)

   mGridEX2.AutoSortColumn = False
   mGridEX2.NotColumnResize = True
   grdData2.AllowEdit = False
   grdData2.ColumnAutoResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   Call ChangeCondition
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetyear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FocusGrid(Optional cboListindex As Long = 0)
On Error GoTo ErrHandle

   If mLock.IsFilling Then GoTo BEFORE_EXIT
   
   Dim Row As Long
   Dim i As Long
   Dim iBookBankNoMaxUnit As Integer
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   Row = grdData1.Row
   If Row <= 0 Or mArray1.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   txtCreateDate.Text = mArray1(Row, COL.create_datetime)
   txtCreateUser.Text = mArray1(Row, COL.create_user)
   txtUpdateDate.Text = mArray1(Row, COL.update_datetime)
   txtUpdateUser.Text = mArray1(Row, COL.update_user)
    
   txtCreditorAddr.Text = mArray1(Row, COL.CREDITOR_ADDR)
   txtCreditorBudgetYear.Text = mArray1(Row, COL.BUDGET_YEAR)
   txtCreditorName.Text = mArray1(Row, COL.CREDITOR_NAME)
   txtCreditorOrg.Text = txtOrgName.Text
   
   txtCrtAmt.Text = mArray1(Row, COL.CRT_AMT)
   txtRpCrtAmt.Text = mArray1(Row, COL.RP_CRT_AMT)
   txtCfCrtAmt.Text = mArray1(Row, COL.CF_CRT_AMT)
   txtBalanceAmt.Text = mArray1(Row, COL.BALANCE_AMT)

   For i = 1 To mCBank.ItemCount
      If mCBank(i, COL_BANK.C_BANK_ID) = mArray1(Row, COL.BANK_ID) Then
         cboBank.listindex = i - 1
         Exit For
      End If
   Next i

   iBookBankNoMaxUnit = GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
   If cboBank.listindex > 1 Then
      If Len(Unformat_BookBankNo(mArray1(Row, COL.BOOK_NO))) = iBookBankNoMaxUnit Then
         mskBookNo.Mask = sAccountFormat
         mskBookNo.Text = IIf(Unformat_BookBankNo(mArray1(Row, COL.BOOK_NO)) = "", sAccountStyle, mArray1(Row, COL.BOOK_NO))
      Else
         mskBookNo.Mask = ""
         mskBookNo.Text = mArray1(Row, COL.BOOK_NO)
      End If
   Else
      If Len(Unformat_BookBankNo(mArray1(Row, COL.BOOK_NO))) = 10 Then
         mskBookNo.Mask = gConstAccountFormat
         mskBookNo.Text = IIf(Unformat_BookBankNo(mArray1(Row, COL.BOOK_NO)) = "", gConstAccount, mArray1(Row, COL.BOOK_NO))
      Else
         mskBookNo.Mask = ""
         mskBookNo.Text = mArray1(Row, COL.BOOK_NO)
      End If
   End If

   Call mLock.LockFilling
   cboStatus.listindex = cboListindex
   Call mLock.UnLockFilling
   Call OnCboStatusChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub OnCboStatusChange()
On Error GoTo ErrHandle
   
   Dim Row As Long
   
   If mLock.IsFilling Then GoTo BEFORE_EXIT
   
   Call InitGrid2
   Row = grdData1.Row
   If Row <= 0 Then
      cmdDetail.Visible = False
      cmdDetailAccount.Visible = False
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboStatus.listindex
      Case 0
         cmdDetail.Visible = False
         cmdDetailAccount.Visible = True
         Call CloneMarray(mCOll_1(Row), mArray2)
      Case 1
         cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
         Call CloneMarray(mCOll_2(Row), mArray2)
         cmdDetail.Visible = mArray2.ItemCount > 0
         cmdDetailAccount.Visible = mArray2.ItemCount > 0
      Case 2
         
         cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
         Call CloneMarray(mCOll_3(Row), mArray2)
         cmdDetail.Visible = mArray2.ItemCount > 0
         cmdDetailAccount.Visible = mArray2.ItemCount > 0
      Case Else
         mArray2.Clear
   End Select
   
   mGridEX2.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCboStatusChange")
   err.Raise gErrhandler.LastErrNo, "OnCboStatusChange", gErrhandler.LastErrMsg
End Sub

Private Sub txtCreditorName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCreditorName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCreditorName_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtCreditorName_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCreditorAddr_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCreditorAddr)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCreditorAddr_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtCreditorAddr_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function ValidateCreditor() As Boolean
On Error GoTo ErrHandle

   ValidateCreditor = False

   Dim iBookBankNoMaxUnit As Integer
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   If Not AccValidate_Lengh(txtCreditorName.Text, lblCreditorName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(txtCreditorName)
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtCreditorAddr.Text, lblCreditorAddr.Caption, 1, 250, True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(txtCreditorAddr)
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(Unformat_BookBankNo(mskBookNo.Text))) <> 0 Or cboBank.listindex > 0 Then
      If cboBank.listindex <= 0 Then
         MsgBox GetMsg(Require_Data_Combo, lblBank.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If ChkSetFocus(cboBank) Then cboBank.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not AccValidate_Lengh(Trim$(Unformat_BookBankNo(mskBookNo.Text)), lblBookNo.Caption, 1, 20, True) Then
         mLock.UnlockUI
         If ChkSetFocus(mskBookNo) Then mskBookNo.SetFocus
         GoTo BEFORE_EXIT
      End If

      If cboBank.listindex > 0 Then
         iBookBankNoMaxUnit = GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
         If mskBookNo.Text = sAccountStyle Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblBookNo.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If ChkSetFocus(mskBookNo) Then mskBookNo.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Len(Trim$(Unformat_BookBankNo(mskBookNo.Text))) <> iBookBankNoMaxUnit Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblBookNo.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If ChkSetFocus(mskBookNo) Then mskBookNo.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If

   ValidateCreditor = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCreditor")
   err.Raise gErrhandler.LastErrNo, "ValidateCreditor", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdCreditor() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   
   A2_UpdCreditor = False
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREDITOR_ID", mCreditorId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREDITOR_NAME", Trim$(txtCreditorName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREDITOR_ADDR", Trim$(txtCreditorAddr.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BANK_ID", mCBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BOOK_NO", Trim$(Unformat_BookBankNo(mskBookNo.Text))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdCreditor", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   A2_UpdCreditor = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdCreditor")
   err.Raise gErrhandler.LastErrNo, "A2_UpdCreditor", gErrhandler.LastErrMsg
End Function

Public Function GetAccountFormat(cbo As ComboBox, ByRef accountStyle As String, ByRef accountFormat As String) As Integer
On Error GoTo ErrHandle
   Dim i As Long
   Dim iBookBankNoMaxUnit As Integer
   iBookBankNoMaxUnit = 0

   If cboBank.listindex <= 0 Then GoTo BEFORE_EXIT
   If mCBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT) <> "" Then
      iBookBankNoMaxUnit = CInt(mCBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT))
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
   err.Raise gErrhandler.LastErrNo, "GetListIndexByText", gErrhandler.LastErrMsg
End Function

Private Sub cboBank_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   Call GetListIndexByText(cboBank)
   If cboBank.listindex < 0 Then GoTo BEFORE_EXIT
   Call GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
   mskBookNo.Mask = sAccountFormat
   mskBookNo.Text = sAccountStyle
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

